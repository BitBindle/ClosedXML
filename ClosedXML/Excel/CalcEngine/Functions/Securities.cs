using System;
using static ClosedXML.Excel.CalcEngine.Functions.DateAndTime;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// The financial functions for bonds, Treasury bills and other securities.
    /// </summary>
    internal static class Securities
    {
        /// <summary>
        /// The par value of <c>ACCRINT</c> and <c>ACCRINTM</c>, if the formula omits it.
        /// </summary>
        private const double DefaultPar = 1000;

        /// <summary>
        /// The first year of the dates in Excel.
        /// </summary>
        private const int MinYear = 1900;

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("ACCRINT", 6, 8, WithDefaults(WithoutOmitted(AdaptAccruedInterest(AccrInt), 6), 4, DefaultPar), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the accrued interest for a security that pays periodic interest
            ce.RegisterFunction("ACCRINTM", 4, 5, WithDefaults(WithoutOmitted(AdaptWithoutLogical(5, static (ctx, x) => AccrIntM(ctx, x[0], x[1], x[2], x[3], x[4])), 4), 3, DefaultPar), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the accrued interest for a security that pays interest at maturity
            ce.RegisterFunction("COUPDAYBS", 3, 4, WithoutOmitted(AdaptWithoutLogical(4, static (ctx, x) => CoupDayBs(ctx, x[0], x[1], x[2], x[3])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the number of days from the beginning of the coupon period to the settlement date
            ce.RegisterFunction("COUPDAYS", 3, 4, WithoutOmitted(AdaptWithoutLogical(4, static (ctx, x) => CoupDays(ctx, x[0], x[1], x[2], x[3])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the number of days in the coupon period that contains the settlement date
            ce.RegisterFunction("COUPDAYSNC", 3, 4, WithoutOmitted(AdaptWithoutLogical(4, static (ctx, x) => CoupDaysNc(ctx, x[0], x[1], x[2], x[3])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the number of days from the settlement date to the next coupon date
            ce.RegisterFunction("COUPNCD", 3, 4, WithoutOmitted(AdaptWithoutLogical(4, static (ctx, x) => CoupNcd(ctx, x[0], x[1], x[2], x[3])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the next coupon date after the settlement date
            ce.RegisterFunction("COUPNUM", 3, 4, WithoutOmitted(AdaptWithoutLogical(4, static (ctx, x) => CoupNum(ctx, x[0], x[1], x[2], x[3])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the number of coupons payable between the settlement date and maturity date
            ce.RegisterFunction("COUPPCD", 3, 4, WithoutOmitted(AdaptWithoutLogical(4, static (ctx, x) => CoupPcd(ctx, x[0], x[1], x[2], x[3])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the previous coupon date before the settlement date
            ce.RegisterFunction("DISC", 4, 5, WithoutOmitted(AdaptWithoutLogical(5, static (ctx, x) => Disc(ctx, x[0], x[1], x[2], x[3], x[4])), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the discount rate for a security
            ce.RegisterFunction("DURATION", 5, 6, WithoutOmitted(AdaptWithoutLogical(6, static (ctx, x) => Duration(ctx, x[0], x[1], x[2], x[3], x[4], x[5])), 5), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the annual duration of a security with periodic interest payments
            ce.RegisterFunction("INTRATE", 4, 5, WithoutOmitted(AdaptWithoutLogical(5, static (ctx, x) => IntRate(ctx, x[0], x[1], x[2], x[3], x[4])), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the interest rate for a fully invested security
            ce.RegisterFunction("MDURATION", 5, 6, WithoutOmitted(AdaptWithoutLogical(6, static (ctx, x) => MDuration(ctx, x[0], x[1], x[2], x[3], x[4], x[5])), 5), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the Macauley modified duration for a security with an assumed par value of $100
            ce.RegisterFunction("ODDFPRICE", 8, 9, WithoutOmitted(AdaptWithoutLogical(9, static (ctx, x) => OddFPrice(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8])), 8), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the price per $100 face value of a security with an odd first period
            ce.RegisterFunction("ODDFYIELD", 8, 9, WithoutOmitted(AdaptWithoutLogical(9, static (ctx, x) => OddFYield(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8])), 8), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the yield of a security with an odd first period
            ce.RegisterFunction("ODDLPRICE", 7, 8, WithoutOmitted(AdaptWithoutLogical(8, static (ctx, x) => OddLPrice(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7])), 7), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the price per $100 face value of a security with an odd last period
            ce.RegisterFunction("ODDLYIELD", 7, 8, WithoutOmitted(AdaptWithoutLogical(8, static (ctx, x) => OddLYield(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7])), 7), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the yield of a security with an odd last period
            ce.RegisterFunction("PRICE", 6, 7, WithoutOmitted(AdaptWithoutLogical(7, static (ctx, x) => Price(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6])), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the price per $100 face value of a security that pays periodic interest
            ce.RegisterFunction("PRICEDISC", 4, 5, WithoutOmitted(AdaptWithoutLogical(5, static (ctx, x) => PriceDisc(ctx, x[0], x[1], x[2], x[3], x[4])), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the price per $100 face value of a discounted security
            ce.RegisterFunction("PRICEMAT", 5, 6, WithoutOmitted(AdaptWithoutLogical(6, static (ctx, x) => PriceMat(ctx, x[0], x[1], x[2], x[3], x[4], x[5])), 5), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the price per $100 face value of a security that pays interest at maturity
            ce.RegisterFunction("RECEIVED", 4, 5, WithoutOmitted(AdaptWithoutLogical(5, static (ctx, x) => Received(ctx, x[0], x[1], x[2], x[3], x[4])), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the amount received at maturity for a fully invested security
            ce.RegisterFunction("TBILLEQ", 3, 3, WithoutOmitted(AdaptWithoutLogical(3, static (ctx, x) => TBillEq(ctx, x[0], x[1], x[2])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the bond-equivalent yield for a Treasury bill
            ce.RegisterFunction("TBILLPRICE", 3, 3, WithoutOmitted(AdaptWithoutLogical(3, static (ctx, x) => TBillPrice(ctx, x[0], x[1], x[2])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the price per $100 face value for a Treasury bill
            ce.RegisterFunction("TBILLYIELD", 3, 3, WithoutOmitted(AdaptWithoutLogical(3, static (ctx, x) => TBillYield(ctx, x[0], x[1], x[2])), 3), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the yield for a Treasury bill
            ce.RegisterFunction("YIELD", 6, 7, WithoutOmitted(AdaptWithoutLogical(7, static (ctx, x) => Yield(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6])), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the yield on a security that pays periodic interest
            ce.RegisterFunction("YIELDDISC", 4, 5, WithoutOmitted(AdaptWithoutLogical(5, static (ctx, x) => YieldDisc(ctx, x[0], x[1], x[2], x[3], x[4])), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the annual yield for a discounted security; for example, a Treasury bill
            ce.RegisterFunction("YIELDMAT", 5, 6, WithoutOmitted(AdaptWithoutLogical(6, static (ctx, x) => YieldMat(ctx, x[0], x[1], x[2], x[3], x[4], x[5])), 5), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the annual yield of a security that pays interest at maturity

            ce.RefuseRanges(
                "ACCRINT", "ACCRINTM", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD",
                "DISC", "DURATION", "INTRATE", "MDURATION", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD",
                "PRICE", "PRICEDISC", "PRICEMAT", "RECEIVED", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "YIELD",
                "YIELDDISC", "YIELDMAT");
        }

        private static ScalarValue AccrInt(CalcContext ctx, double issue, double firstInterest, double settlement, double rate, double par, double frequency, double basis, bool fromIssue)
        {
            if (!TryGetDate(ctx, firstInterest, out DateParts firstInterestDate))
                return XLError.IncompatibleValue;

            if (!Term.Create(ctx, issue, settlement, basis).TryPickT0(out var term, out var error))
                return error;

            if (rate <= 0 || par <= 0 || !TryGetFrequency(frequency, out var couponsPerYear))
                return XLError.NumberInvalid;

            var (issueDate, settlementDate, dayCount) = term;

            // The interest of the last period starts one period before the first interest date, also if the settlement is
            // before that date. Then the number of days is negative, and it corrects the full periods below.
            var schedule = new CouponSchedule(firstInterestDate, couponsPerYear);
            var lastPeriod = -1;
            if (fromIssue && settlementDate > firstInterestDate)
            {
                lastPeriod = schedule.GetIndex(settlementDate);
                if (schedule.GetDate(lastPeriod) == settlementDate)
                    lastPeriod--;
            }

            // Excel uses the length of the period before the first interest date also for a later period.
            var lastPeriodStart = schedule.GetDate(lastPeriod);
            if (lastPeriodStart.Year < MinYear)
                return XLError.NumberInvalid;

            var start = issueDate > lastPeriodStart ? issueDate : lastPeriodStart;
            var periods = dayCount.GetDays(start, settlementDate) / dayCount.GetPeriodLength(schedule.GetDate(-1), firstInterestDate, couponsPerYear);
            if (lastPeriodStart > issueDate)
            {
                var firstPeriod = schedule.GetIndex(issueDate);
                var firstPeriodStart = schedule.GetDate(firstPeriod);
                if (firstPeriodStart.Year < MinYear)
                    return XLError.NumberInvalid;

                var fullPeriods = lastPeriod - firstPeriod;
                if (issueDate > firstPeriodStart)
                {
                    var firstPeriodEnd = schedule.GetDate(firstPeriod + 1);
                    periods += dayCount.GetDays(issueDate, firstPeriodEnd) / dayCount.GetQuasiPeriodLength(firstPeriodStart, firstPeriodEnd, couponsPerYear);
                    fullPeriods--;
                }

                // Excel does not count the full periods if calc_method is FALSE. Its documentation says something different.
                if (fromIssue)
                    periods += fullPeriods;
            }

            return par * rate / couponsPerYear * periods;
        }

        private static ScalarValue AccrIntM(CalcContext ctx, double issue, double settlement, double rate, double par, double basis)
        {
            if (!Term.Create(ctx, issue, settlement, basis).TryPickT0(out var term, out var error))
                return error;

            if (rate <= 0 || par <= 0)
                return XLError.NumberInvalid;

            return par * rate * term.GetYears(ctx);
        }

        private static ScalarValue CoupDayBs(CalcContext ctx, double settlement, double maturity, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            return period.AccruedDays;
        }

        private static ScalarValue CoupDays(CalcContext ctx, double settlement, double maturity, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            // Excel gets each date from the next one, starting at the maturity. So the day of the month does not grow again after
            // a short month, and the length can be different from the days between COUPPCD and COUPNCD.
            _ = TryGetDate(ctx, maturity, out DateParts end);
            for (var i = 1; i < period.CouponCount; i++)
            {
                ctx.ThrowIfCancelled();
                end = end.AddMonths(-12 / period.Frequency);
            }

            return period.DayCount.GetPeriodLength(end.AddMonths(-12 / period.Frequency), end, period.Frequency);
        }

        private static ScalarValue CoupDaysNc(CalcContext ctx, double settlement, double maturity, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            return period.DayCount.GetScheduleDays(period.Start, period.End) - period.AccruedDays;
        }

        private static ScalarValue CoupNcd(CalcContext ctx, double settlement, double maturity, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            return period.End.ToSerialDate(ctx).Match<ScalarValue>(static date => date, static dateError => dateError);
        }

        private static ScalarValue CoupNum(CalcContext ctx, double settlement, double maturity, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis, needsStart: true).TryPickT0(out var period, out var error))
                return error;

            return period.CouponCount;
        }

        private static ScalarValue CoupPcd(CalcContext ctx, double settlement, double maturity, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            return period.Start.ToSerialDate(ctx).Match<ScalarValue>(static date => date, static dateError => dateError);
        }

        private static ScalarValue Disc(CalcContext ctx, double settlement, double maturity, double price, double redemption, double basis)
        {
            if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                return error;

            if (price <= 0 || redemption <= 0)
                return XLError.NumberInvalid;

            return (redemption - price) / redemption / term.GetYears(ctx);
        }

        private static ScalarValue Duration(CalcContext ctx, double settlement, double maturity, double couponRate, double yield, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis, needsStart: true).TryPickT0(out var period, out var error))
                return error;

            if (couponRate < 0 || yield < 0)
                return XLError.NumberInvalid;

            return GetDuration(ctx, period, couponRate, yield);
        }

        private static ScalarValue MDuration(CalcContext ctx, double settlement, double maturity, double couponRate, double yield, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis, needsStart: true).TryPickT0(out var period, out var error))
                return error;

            if (couponRate < 0 || yield < 0)
                return XLError.NumberInvalid;

            return GetDuration(ctx, period, couponRate, yield) / (1 + yield / period.Frequency);
        }

        /// <summary>
        /// Get the Macaulay duration. It is the average time of the payments in years. The weight of a payment is its
        /// present value.
        /// </summary>
        private static double GetDuration(CalcContext ctx, CouponPeriod period, double couponRate, double yield)
        {
            // The common factor of all present values has no effect on the average, so the first weight is 1.
            var timeToFirstCoupon = period.TimeToEnd;
            var timeToMaturity = timeToFirstCoupon + period.CouponCount - 1;

            // The weight of the redemption can be too small for a double, so there would be no weight at all.
            if (couponRate == 0)
                return timeToMaturity / period.Frequency;

            var coupon = 100 * couponRate / period.Frequency;
            var discount = 1 / (1 + yield / period.Frequency);
            var weight = 1.0;
            var weights = 0.0;
            var weightedTimes = 0.0;
            for (var i = 0; i < period.CouponCount; i++)
            {
                ctx.ThrowIfCancelled();
                if (i > 0)
                    weight *= discount;

                weights += coupon * weight;
                weightedTimes += coupon * weight * (timeToFirstCoupon + i);
            }

            weights += 100 * weight;
            weightedTimes += 100 * weight * timeToMaturity;
            return weightedTimes / weights / period.Frequency;
        }

        private static ScalarValue IntRate(CalcContext ctx, double settlement, double maturity, double investment, double redemption, double basis)
        {
            if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                return error;

            if (investment <= 0 || redemption <= 0)
                return XLError.NumberInvalid;

            return (redemption - investment) / investment / term.GetYears(ctx);
        }

        private static ScalarValue OddFPrice(CalcContext ctx, double settlement, double maturity, double issue, double firstCoupon, double rate, double yield, double redemption, double frequency, double basis)
        {
            if (!GetOddFirstPayments(ctx, settlement, maturity, issue, firstCoupon, rate, redemption, frequency, basis).TryPickT0(out var payments, out var error))
                return error;

            if (yield < 0)
                return XLError.NumberInvalid;

            return payments.GetPrice(yield / payments.Frequency);
        }

        private static ScalarValue OddFYield(CalcContext ctx, double settlement, double maturity, double issue, double firstCoupon, double rate, double price, double redemption, double frequency, double basis)
        {
            if (!GetOddFirstPayments(ctx, settlement, maturity, issue, firstCoupon, rate, redemption, frequency, basis).TryPickT0(out var payments, out var error))
                return error;

            if (price <= 0)
                return XLError.NumberInvalid;

            return FindYield(ctx, payments, price);
        }

        /// <summary>
        /// Get the payments of a security with a short or long first period. The first period has one or more quasi-coupon
        /// periods.
        /// </summary>
        private static OneOf<Payments, XLError> GetOddFirstPayments(CalcContext ctx, double settlement, double maturity, double issue, double firstCoupon, double rate, double redemption, double frequency, double basis)
        {
            if (!TryGetDate(ctx, issue, out DateParts issueDate) || !TryGetDate(ctx, firstCoupon, out DateParts firstCouponDate))
                return XLError.IncompatibleValue;

            if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                return error;

            var (settlementDate, maturityDate, dayCount) = term;
            if (!(maturityDate > firstCouponDate) || !(firstCouponDate > settlementDate) || !(settlementDate > issueDate))
                return XLError.NumberInvalid;

            if (rate < 0 || !TryGetFrequency(frequency, out var couponsPerYear))
                return XLError.NumberInvalid;

            // The first coupon must have a date of the coupon schedule.
            var maturitySchedule = new CouponSchedule(maturityDate, couponsPerYear);
            var firstCouponIndex = maturitySchedule.GetIndex(firstCouponDate);
            if (maturitySchedule.GetDate(firstCouponIndex) != firstCouponDate)
                return XLError.NumberInvalid;

            var schedule = new CouponSchedule(firstCouponDate, couponsPerYear);
            var settlementIndex = schedule.GetIndex(settlementDate);
            var settlementPeriodStart = schedule.GetDate(settlementIndex);
            var settlementPeriodEnd = schedule.GetDate(settlementIndex + 1);
            var periodLength = dayCount.GetPeriodLength(settlementPeriodStart, settlementPeriodEnd, couponsPerYear);
            var coupon = 100 * rate / couponsPerYear;
            var regularCoupons = -firstCouponIndex;
            var daysToFirstCoupon = dayCount.GetDays(issueDate, firstCouponDate);
            if (daysToFirstCoupon < periodLength)
            {
                return new Payments(
                    couponsPerYear,
                    coupon,
                    daysToFirstCoupon / periodLength,
                    dayCount.GetDays(issueDate, settlementDate) / periodLength,
                    dayCount.GetDays(settlementDate, firstCouponDate) / periodLength,
                    regularCoupons,
                    redemption);
            }

            // The quasi-coupon periods end at the first coupon. Excel gets each date from the next one, so the day of the
            // month does not grow again after a short month.
            var firstPeriods = 0.0;
            var accruedPeriods = 0.0;
            var end = firstCouponDate;
            for (var period = -schedule.GetIndex(issueDate); period > 0; period--)
            {
                ctx.ThrowIfCancelled();
                var start = end.AddMonths(-12 / couponsPerYear);
                var length = dayCount.GetPeriodLength(start, end, couponsPerYear);
                firstPeriods += period > 1 ? 1 : dayCount.GetDays(issueDate, end) / length;
                if (settlementDate > start)
                {
                    var accruedStart = issueDate > start ? issueDate : start;
                    var accruedEnd = end > settlementDate ? settlementDate : end;
                    accruedPeriods += dayCount.GetDays(accruedStart, accruedEnd) / length;
                }

                end = start;
            }

            // Excel discounts all payments for one more period if the first coupon is at the end of a month and the settlement
            // is in the middle of a month without a coupon date.
            var fullPeriods = -settlementIndex - 1;
            if (firstCouponDate.IsLastDayOfMonth() && !settlementDate.IsLastDayOfMonth() && settlementDate.Month != settlementPeriodEnd.Month && settlementDate.Month != settlementPeriodStart.Month)
                fullPeriods++;

            var daysToPeriodEnd = dayCount.GetDaysToPeriodEnd(settlementPeriodStart, settlementDate, settlementPeriodEnd, periodLength);
            return new Payments(
                couponsPerYear,
                coupon,
                firstPeriods,
                accruedPeriods,
                fullPeriods + daysToPeriodEnd / periodLength,
                regularCoupons,
                redemption);
        }

        private static ScalarValue OddLPrice(CalcContext ctx, double settlement, double maturity, double lastInterest, double rate, double yield, double redemption, double frequency, double basis)
        {
            if (!OddLastPeriod.Create(ctx, settlement, maturity, lastInterest, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            if (rate < 0 || yield < 0)
                return XLError.NumberInvalid;

            var coupon = 100 * rate / period.Frequency;
            return (redemption + coupon * period.Length) / (1 + yield / period.Frequency * period.Remaining) - coupon * period.Accrued;
        }

        private static ScalarValue OddLYield(CalcContext ctx, double settlement, double maturity, double lastInterest, double rate, double price, double redemption, double frequency, double basis)
        {
            if (!OddLastPeriod.Create(ctx, settlement, maturity, lastInterest, frequency, basis).TryPickT0(out var period, out var error))
                return error;

            if (rate < 0 || price <= 0)
                return XLError.NumberInvalid;

            var coupon = 100 * rate / period.Frequency;
            var paid = price + coupon * period.Accrued;
            return (redemption + coupon * period.Length - paid) / paid * period.Frequency / period.Remaining;
        }

        private static ScalarValue Price(CalcContext ctx, double settlement, double maturity, double rate, double yield, double redemption, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis, needsStart: true).TryPickT0(out var period, out var error))
                return error;

            if (rate < 0 || yield < 0 || redemption <= 0)
                return XLError.NumberInvalid;

            if (period.CouponCount == 1)
            {
                // The last period uses simple interest.
                var coupon = 100 * rate / period.Frequency;
                return (redemption + coupon) / (1 + yield / period.Frequency * period.TimeToEnd) - coupon * period.AccruedDays / period.Length;
            }

            return GetPayments(period, rate, redemption).GetPrice(yield / period.Frequency);
        }

        private static ScalarValue PriceDisc(CalcContext ctx, double settlement, double maturity, double discount, double redemption, double basis)
        {
            if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                return error;

            if (discount <= 0 || redemption <= 0)
                return XLError.NumberInvalid;

            return redemption - discount * redemption * term.GetYears(ctx);
        }

        private static ScalarValue PriceMat(CalcContext ctx, double settlement, double maturity, double issue, double rate, double yield, double basis)
        {
            if (!InterestAtMaturity.Create(ctx, settlement, maturity, issue, basis).TryPickT0(out var term, out var error))
                return error;

            // Excel does not accept a settlement at the issue date. Its documentation does not say this.
            if (Math.Truncate(issue) == Math.Truncate(settlement))
                return XLError.NumberInvalid;

            if (rate < 0 || yield < 0)
                return XLError.NumberInvalid;

            return 100 * ((1 + term.Total * rate) / (1 + term.Remaining * yield) - term.Accrued * rate);
        }

        private static ScalarValue Received(CalcContext ctx, double settlement, double maturity, double investment, double discount, double basis)
        {
            if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                return error;

            // The discount can't take the full amount.
            var remainder = 1 - discount * term.GetYears(ctx);
            if (investment <= 0 || discount <= 0 || remainder <= 0)
                return XLError.NumberInvalid;

            return investment / remainder;
        }

        private static ScalarValue TBillEq(CalcContext ctx, double settlement, double maturity, double discount)
        {
            if (!GetTreasuryBillDays(ctx, settlement, maturity).TryPickT0(out var days, out var error))
                return error;

            var price = 1 - discount * days / 360;
            if (discount <= 0 || price <= 0)
                return XLError.NumberInvalid;

            // The documentation has only the formula for a bill of a half year or less. A longer bill is equivalent to a
            // bond that pays interest after a half year. The yield is the positive root of a quadratic equation.
            const int halfYear = 182;
            if (days <= halfYear)
                return 365 * discount / (360 - discount * days);

            var years = days / (days == 366 ? 366.0 : 365.0);
            var periodYears = 2 * years - 1;
            return 2 * (Math.Sqrt(years * years - periodYears * (1 - 1 / price)) - years) / periodYears;
        }

        private static ScalarValue TBillPrice(CalcContext ctx, double settlement, double maturity, double discount)
        {
            if (!GetTreasuryBillDays(ctx, settlement, maturity).TryPickT0(out var days, out var error))
                return error;

            var price = 100 * (1 - discount * days / 360);
            if (discount <= 0 || price <= 0)
                return XLError.NumberInvalid;

            return price;
        }

        private static ScalarValue TBillYield(CalcContext ctx, double settlement, double maturity, double price)
        {
            if (!GetTreasuryBillDays(ctx, settlement, maturity).TryPickT0(out var days, out var error))
                return error;

            if (price <= 0 || days == 0)
                return XLError.NumberInvalid;

            return (100 - price) / price * 360 / days;
        }

        /// <summary>
        /// Get the number of days from the settlement to the maturity of a Treasury bill. It has a term of one year or less.
        /// </summary>
        private static OneOf<int, XLError> GetTreasuryBillDays(CalcContext ctx, double settlement, double maturity)
        {
            if (!TryGetDate(ctx, settlement, out DateParts settlementDate) || !TryGetDate(ctx, maturity, out DateParts maturityDate))
                return XLError.IncompatibleValue;

            if (settlementDate > maturityDate || maturityDate > settlementDate.AddMonths(12))
                return XLError.NumberInvalid;

            return maturityDate.SerialDate - settlementDate.SerialDate;
        }

        private static ScalarValue Yield(CalcContext ctx, double settlement, double maturity, double rate, double price, double redemption, double frequency, double basis)
        {
            if (!CouponPeriod.Create(ctx, settlement, maturity, frequency, basis, needsStart: true).TryPickT0(out var period, out var error))
                return error;

            if (rate < 0 || price <= 0 || redemption <= 0)
                return XLError.NumberInvalid;

            if (period.CouponCount == 1)
            {
                var coupon = 100 * rate / period.Frequency;
                var paid = price + coupon * period.AccruedDays / period.Length;
                return (redemption + coupon - paid) / paid * period.Frequency / period.TimeToEnd;
            }

            return FindYield(ctx, GetPayments(period, rate, redemption), price);
        }

        private static ScalarValue YieldDisc(CalcContext ctx, double settlement, double maturity, double price, double redemption, double basis)
        {
            if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                return error;

            if (price <= 0 || redemption <= 0)
                return XLError.NumberInvalid;

            return (redemption - price) / price / term.GetYears(ctx);
        }

        private static ScalarValue YieldMat(CalcContext ctx, double settlement, double maturity, double issue, double rate, double price, double basis)
        {
            if (!InterestAtMaturity.Create(ctx, settlement, maturity, issue, basis).TryPickT0(out var term, out var error))
                return error;

            if (rate < 0 || price <= 0)
                return XLError.NumberInvalid;

            var paid = price / 100 + term.Accrued * rate;
            return (1 + term.Total * rate - paid) / paid / term.Remaining;
        }

        private static Payments GetPayments(CouponPeriod period, double rate, double redemption)
        {
            return new Payments(
                period.Frequency,
                100 * rate / period.Frequency,
                1,
                period.AccruedDays / period.Length,
                period.TimeToEnd,
                period.CouponCount - 1,
                redemption);
        }

        /// <summary>
        /// Find the annual yield for a price.
        /// </summary>
        private static ScalarValue FindYield(CalcContext ctx, Payments payments, double price)
        {
            const double guess = 0.05;

            // The logarithm of the largest double.
            const double maxLogarithm = 709;
            var rate = Financial.FindRateNearGuess(ctx, guess, rate => payments.GetPrice(rate) - price, maxLogarithm);
            return rate.TryPickNumber(out var periodRate) ? periodRate * payments.Frequency : rate;
        }

        private static bool TryGetFrequency(double frequency, out int couponsPerYear)
        {
            // An invalid number must not have an overflow.
            couponsPerYear = frequency is >= 1 and < 5 ? (int)frequency : 0;
            return couponsPerYear is 1 or 2 or 4;
        }

        private static bool TryGetDate(CalcContext ctx, double serialDateTime, out DateParts date)
        {
            if (!DateAndTime.TryGetDate(ctx, serialDateTime, out int serialDate))
            {
                date = default;
                return false;
            }

            date = DateParts.From(serialDate);
            return true;
        }

        /// <summary>
        /// The time between two dates, e.g. from the settlement to the maturity.
        /// </summary>
        private readonly record struct Term(DateParts Start, DateParts End, DayCount DayCount)
        {
            internal static OneOf<Term, XLError> Create(CalcContext ctx, double start, double end, double basis)
            {
                if (!TryGetDate(ctx, start, out DateParts startDate) || !TryGetDate(ctx, end, out DateParts endDate))
                    return XLError.IncompatibleValue;

                if (!DayCount.TryCreate(basis, out var dayCount) || !(endDate > startDate))
                    return XLError.NumberInvalid;

                return new Term(startDate, endDate, dayCount);
            }

            internal double GetYears(CalcContext ctx) => DayCount.GetDays(Start, End) / DayCount.GetYearLength(ctx, Start, End);
        }

        /// <summary>
        /// The times in years of a security that pays interest at maturity.
        /// </summary>
        /// <param name="Total">The time from the issue to the maturity.</param>
        /// <param name="Accrued">The time from the issue to the settlement.</param>
        private readonly record struct InterestAtMaturity(double Total, double Accrued)
        {
            /// <summary>
            /// The time from the settlement to the maturity.
            /// </summary>
            internal double Remaining => Total - Accrued;

            internal static OneOf<InterestAtMaturity, XLError> Create(CalcContext ctx, double settlement, double maturity, double issue, double basis)
            {
                if (!TryGetDate(ctx, issue, out DateParts issueDate))
                    return XLError.IncompatibleValue;

                if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                    return error;

                var (settlementDate, maturityDate, dayCount) = term;
                if (issueDate > settlementDate)
                    return XLError.NumberInvalid;

                // All times use the year of the time from the issue to the settlement.
                var yearLength = dayCount.GetYearLength(ctx, issueDate, settlementDate);
                return new InterestAtMaturity(
                    dayCount.GetDays(issueDate, maturityDate) / yearLength,
                    dayCount.GetDays(issueDate, settlementDate) / yearLength);
            }
        }

        /// <summary>
        /// The coupon period that contains the settlement.
        /// </summary>
        /// <param name="Start">The last coupon date that is not after the settlement. It is not before the first date of Excel.</param>
        /// <param name="End">The first coupon date after the settlement.</param>
        /// <param name="AccruedDays">The number of days from the start to the settlement.</param>
        /// <param name="CouponCount">The number of coupons from the settlement to the maturity.</param>
        /// <param name="Frequency">The number of coupons per year.</param>
        /// <param name="DayCount">The day count convention.</param>
        private readonly record struct CouponPeriod(DateParts Start, DateParts End, int AccruedDays, int CouponCount, int Frequency, DayCount DayCount)
        {
            internal double Length => DayCount.GetPeriodLength(Start, End, Frequency);

            /// <summary>
            /// The time from the settlement to the end. The length of the period is 1.
            /// </summary>
            internal double TimeToEnd => (Length - AccruedDays) / Length;

            /// <summary>
            /// Get the coupon period of a settlement.
            /// </summary>
            /// <param name="ctx">Calculation context.</param>
            /// <param name="settlement">The settlement date.</param>
            /// <param name="maturity">The maturity date.</param>
            /// <param name="frequency">The number of coupons per year.</param>
            /// <param name="basis">The day count basis.</param>
            /// <param name="needsStart">Is a period that starts before the first date of Excel an error?</param>
            internal static OneOf<CouponPeriod, XLError> Create(CalcContext ctx, double settlement, double maturity, double frequency, double basis, bool needsStart = false)
            {
                if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                    return error;

                if (!TryGetFrequency(frequency, out var couponsPerYear))
                    return XLError.NumberInvalid;

                var (settlementDate, maturityDate, dayCount) = term;
                var schedule = new CouponSchedule(maturityDate, couponsPerYear);
                var index = schedule.GetIndex(settlementDate);
                var start = schedule.GetDate(index);
                if (start.Year < MinYear)
                {
                    if (needsStart)
                        return XLError.NumberInvalid;

                    start = DateParts.Epoch1900;
                }

                return new CouponPeriod(start, schedule.GetDate(index + 1), dayCount.GetDays(start, settlementDate), -index, couponsPerYear, dayCount);
            }
        }

        /// <summary>
        /// The last period of a security with a short or long last period. All times are in quasi-coupon periods.
        /// </summary>
        /// <param name="Length">The time from the last interest date to the maturity.</param>
        /// <param name="Accrued">The time from the last interest date to the settlement.</param>
        /// <param name="Remaining">The time from the settlement to the maturity.</param>
        /// <param name="Frequency">The number of coupons per year.</param>
        private readonly record struct OddLastPeriod(double Length, double Accrued, double Remaining, int Frequency)
        {
            internal static OneOf<OddLastPeriod, XLError> Create(CalcContext ctx, double settlement, double maturity, double lastInterest, double frequency, double basis)
            {
                if (!TryGetDate(ctx, lastInterest, out DateParts lastInterestDate))
                    return XLError.IncompatibleValue;

                if (!Term.Create(ctx, settlement, maturity, basis).TryPickT0(out var term, out var error))
                    return error;

                var (settlementDate, maturityDate, dayCount) = term;
                if (!(settlementDate > lastInterestDate) || !TryGetFrequency(frequency, out var couponsPerYear))
                    return XLError.NumberInvalid;

                // Excel gets each date from the previous one, so the day of the month does not grow again after a short
                // month. The number of periods comes from the coupon dates of the maturity. So the last period can end a few
                // days before the maturity, but the interest is for all days.
                var length = 0.0;
                var accrued = 0.0;
                var remaining = 0.0;
                var start = lastInterestDate;
                for (var period = -new CouponSchedule(maturityDate, couponsPerYear).GetIndex(lastInterestDate); period > 0; period--)
                {
                    ctx.ThrowIfCancelled();
                    var end = start.AddMonths(12 / couponsPerYear);
                    double periodDays = dayCount.GetScheduleDays(start, end);
                    var paidDays = period > 1 ? periodDays : dayCount.GetScheduleDays(start, maturityDate);
                    length += paidDays / periodDays;
                    if (settlementDate > end)
                        accrued += paidDays / periodDays;
                    else if (settlementDate > start)
                        accrued += dayCount.GetDays(start, settlementDate) / periodDays;

                    var remainingStart = settlementDate > start ? settlementDate : start;
                    var remainingEnd = end > maturityDate ? maturityDate : end;
                    if (remainingEnd > remainingStart)
                        remaining += dayCount.GetDays(remainingStart, remainingEnd) / periodDays;

                    start = end;
                }

                return new OddLastPeriod(length, accrued, remaining, couponsPerYear);
            }
        }

        /// <summary>
        /// The payments of a security after the settlement: the coupons and the redemption at the last coupon.
        /// </summary>
        /// <param name="Frequency">The number of coupons per year.</param>
        /// <param name="Coupon">The interest of one full period.</param>
        /// <param name="FirstPeriods">The first coupon pays the interest for this number of periods.</param>
        /// <param name="AccruedPeriods">The buyer pays the interest for this number of periods to the seller.</param>
        /// <param name="TimeToFirstCoupon">The number of periods from the settlement to the first coupon.</param>
        /// <param name="RegularCoupons">The number of coupons after the first one.</param>
        /// <param name="Redemption">The redemption value.</param>
        private readonly record struct Payments(int Frequency, double Coupon, double FirstPeriods, double AccruedPeriods, double TimeToFirstCoupon, int RegularCoupons, double Redemption)
        {
            /// <summary>
            /// Get the present value of the payments without the accrued interest.
            /// </summary>
            /// <param name="rate">The yield of one period. It is greater than -1.</param>
            internal double GetPrice(double rate)
            {
                var price = Redemption * Math.Pow(1 + rate, -(TimeToFirstCoupon + RegularCoupons));

                // The sum of the discount factors can be infinite, so do not multiply it by zero.
                if (Coupon == 0)
                    return price;

                price += Coupon * FirstPeriods * Math.Pow(1 + rate, -TimeToFirstCoupon);
                if (RegularCoupons > 0)
                    price += Coupon * GetAnnuity(rate) * Math.Pow(1 + rate, -TimeToFirstCoupon);

                return price - Coupon * AccruedPeriods;
            }

            /// <summary>
            /// The present value at the first coupon of the regular coupons, if each of them pays 1. The sum has no loop,
            /// because a security can have 32,000 coupons and the search of a yield needs many prices.
            /// </summary>
            private double GetAnnuity(double rate)
            {
                return rate == 0
                    ? RegularCoupons
                    : -XLMath.ExpMinusOne(-RegularCoupons * XLMath.LogOnePlus(rate)) / rate;
            }
        }
    }
}
