using System;
using System.Collections.Generic;
using ClosedXML.Excel.CalcEngine.Functions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class Financial
    {
        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("AMORDEGRC", 6, 7, WithoutOmitted(AdaptWithoutLogical(7, static (ctx, x) => Depreciation.AmorDegrc(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6]), Depreciation.CheckArgument), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the depreciation for each accounting period by using a depreciation coefficient
            ce.RegisterFunction("AMORLINC", 6, 7, WithoutOmitted(AdaptWithoutLogical(7, static (ctx, x) => Depreciation.AmorLinc(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6]), Depreciation.CheckArgument), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the depreciation for each accounting period
            ce.RegisterFunction("CUMIPMT", 6, 6, WithoutOmitted(AdaptWithoutLogical(6, static (_, x) => SumPeriods(x[0], x[1], x[2], x[3], x[4], x[5], principal: false)), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the cumulative interest paid between two periods
            ce.RegisterFunction("CUMPRINC", 6, 6, WithoutOmitted(AdaptWithoutLogical(6, static (_, x) => SumPeriods(x[0], x[1], x[2], x[3], x[4], x[5], principal: true)), 6), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the cumulative principal paid on a loan between two periods
            ce.RegisterFunction("DB", 4, 5, AdaptLastTwoOptional(Depreciation.Db, 0, 12), FunctionFlags.Scalar); // Returns the depreciation of an asset for a specified period by using the fixed-declining balance method
            ce.RegisterFunction("DDB", 4, 5, AdaptLastTwoOptional(Depreciation.Ddb, 0, 2), FunctionFlags.Scalar); // Returns the depreciation of an asset for a specified period by using the double-declining balance method or some other method that you specify
            ce.RegisterFunction("DOLLARDE", 2, 2, WithoutOmitted(AdaptWithoutLogical(DollarDe), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a dollar price, expressed as a fraction, into a dollar price, expressed as a decimal number
            ce.RegisterFunction("DOLLARFR", 2, 2, WithoutOmitted(AdaptWithoutLogical(DollarFr), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a dollar price, expressed as a decimal number, into a dollar price, expressed as a fraction
            ce.RegisterFunction("EFFECT", 2, 2, WithoutOmitted(AdaptWithoutLogical(Effect), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the effective annual interest rate
            ce.RegisterFunction("FV", 3, 5, AdaptLastTwoOptional(Fv, 0, 0), FunctionFlags.Scalar); // Returns the future value of an investment
            ce.RegisterFunction("FVSCHEDULE", 2, 2, WithoutOmitted(AdaptFvSchedule(FvSchedule), 2), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Returns the future value of an initial principal after applying a series of compound interest rates
            ce.RegisterFunction("IPMT", 4, 6, AdaptLastTwoOptional(Ipmt, 0, 0), FunctionFlags.Scalar); // Returns the interest payment for an investment for a given period
            ce.RegisterFunction("IRR", 1, 2, AdaptLastOptional(Irr, 0.1), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Only, 0); // Returns the internal rate of return for a series of cash flows
            ce.RegisterFunction("ISPMT", 4, 4, Adapt(IsPmt), FunctionFlags.Scalar); // Calculates the interest paid during a specific period of an investment
            ce.RegisterFunction("MIRR", 3, 3, Adapt(Mirr), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Only, 0); // Returns the internal rate of return where positive and negative cash flows are financed at different rates
            ce.RegisterFunction("NOMINAL", 2, 2, WithoutOmitted(AdaptWithoutLogical(Nominal), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the annual nominal interest rate
            ce.RegisterFunction("NPER", 3, 5, AdaptLastTwoOptional(Nper, 0, 0), FunctionFlags.Scalar); // Returns the number of periods for an investment
            ce.RegisterFunction("NPV", 2, 255, Adapt(Npv), FunctionFlags.Range, AllowRange.Except, 0); // Returns the net present value of an investment based on a series of periodic cash flows and a discount rate
            ce.RegisterFunction("PDURATION", 3, 3, Adapt(PDuration), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the number of periods required by an investment to reach a specified value
            ce.RegisterFunction("PMT", 3, 5, AdaptLastTwoOptional(Pmt, 0, 0), FunctionFlags.Scalar); // Returns the periodic payment for an annuity
            ce.RegisterFunction("PPMT", 4, 6, AdaptLastTwoOptional(Ppmt, 0, 0), FunctionFlags.Scalar); // Returns the payment on the principal for an investment for a given period
            ce.RegisterFunction("PV", 3, 5, AdaptLastTwoOptional(Pv, 0, 0), FunctionFlags.Scalar); // Returns the present value of an investment
            ce.RegisterFunction("RATE", 3, 6, AdaptLastThreeOptional(Rate, 0, 0, 0.1), FunctionFlags.Scalar); // Returns the interest rate per period of an annuity
            ce.RegisterFunction("RRI", 3, 3, Adapt(Rri), FunctionFlags.Scalar | FunctionFlags.Future); // Returns an equivalent interest rate for the growth of an investment
            ce.RegisterFunction("SLN", 3, 3, Adapt(Sln), FunctionFlags.Scalar); // Returns the straight-line depreciation of an asset for one period
            ce.RegisterFunction("SYD", 4, 4, Adapt(Depreciation.Syd), FunctionFlags.Scalar); // Returns the sum-of-years' digits depreciation of an asset for a specified period
            ce.RegisterFunction("VDB", 5, 7, AdaptVdb(Depreciation.Vdb, 2), FunctionFlags.Scalar); // Returns the depreciation of an asset for a specified or partial period by using a declining balance method
            ce.RegisterFunction("XIRR", 2, 3, WithoutOmitted(WithDefaults(WithoutLogical(AdaptLastOptional(XIrr, 0.1), 2), 2, 0.1), 2), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0, 1); // Returns the internal rate of return for a schedule of cash flows that is not necessarily periodic
            ce.RegisterFunction("XNPV", 3, 3, WithoutOmitted(WithoutLogical(Adapt(XNpv), 0), 3), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Except, 0); // Returns the net present value for a schedule of cash flows that is not necessarily periodic

            ce.RefuseRanges(
                "AMORDEGRC", "AMORLINC", "CUMIPMT", "CUMPRINC", "DOLLARDE", "DOLLARFR", "EFFECT", "FVSCHEDULE",
                "NOMINAL", "XIRR", "XNPV");
            ce.RefuseSheetRanges(XLError.IncompatibleValue, "IRR");
        }

        /// <summary>
        /// Sum the interest or the principal parts of the payments from the start period to the end period.
        /// </summary>
        private static ScalarValue SumPeriods(double rate, double numberOfPayments, double presentValue, double startPeriod, double endPeriod, double type, bool principal)
        {
            if (rate <= 0 || presentValue <= 0)
                return XLError.NumberInvalid;

            if (startPeriod < 1 || startPeriod > endPeriod || endPeriod > numberOfPayments || type is not (0 or 1))
                return XLError.NumberInvalid;

            // The sum has only the whole periods in the interval.
            startPeriod = Math.Ceiling(startPeriod);
            endPeriod = Math.Floor(endPeriod);

            return principal
                ? Annuity.GetPrincipalSum(rate, numberOfPayments, presentValue, startPeriod, endPeriod, type != 0)
                : Annuity.GetInterestSum(rate, numberOfPayments, presentValue, startPeriod, endPeriod, type != 0);
        }

        private static ScalarValue DollarDe(CalcContext ctx, double fractionalDollar, double fraction)
        {
            if (!TryGetDollarFraction(fraction, out var denominator, out var scale, out var error))
                return error;

            var integer = Math.Truncate(fractionalDollar);
            var decimalPart = RegisterMath.Divide(RegisterMath.Multiply(fractionalDollar - integer, scale), denominator);
            return XLMath.ToZeroIfSubnormal(RegisterMath.Add(integer, decimalPart));
        }

        private static ScalarValue DollarFr(CalcContext ctx, double decimalDollar, double fraction)
        {
            if (!TryGetDollarFraction(fraction, out var denominator, out var scale, out var error))
                return error;

            var integer = Math.Truncate(decimalDollar);
            var numerator = RegisterMath.Divide(RegisterMath.Multiply(decimalDollar - integer, denominator), scale);
            return XLMath.ToZeroIfSubnormal(RegisterMath.Add(integer, numerator));
        }

        /// <summary>
        /// Get the denominator of a price and the power of ten that moves the numerator after the decimal point. A
        /// denominator from 11 to 100 has a numerator with two digits.
        /// </summary>
        private static bool TryGetDollarFraction(double fraction, out double denominator, out double scale, out XLError error)
        {
            denominator = Math.Truncate(fraction);
            scale = 0;
            error = fraction < 0 ? XLError.NumberInvalid : XLError.DivisionByZero;
            if (!(denominator >= 1))
                return false;

            // There is no larger power of ten.
            const int maxExponent = 308;
            var exponent = Math.Ceiling(ElementaryMath.Log10(denominator));
            error = XLError.NumberInvalid;
            if (exponent > maxExponent)
                return false;

            scale = XLMath.PowOfTen((int)exponent);
            return true;
        }

        private static ScalarValue Effect(CalcContext ctx, double nominalRate, double periodsPerYear)
        {
            periodsPerYear = Math.Truncate(periodsPerYear);
            if (nominalRate <= 0 || periodsPerYear < 1)
                return XLError.NumberInvalid;

            var growth = RegisterMath.Add(1, RegisterMath.Divide(nominalRate, periodsPerYear));
            return XLMath.Pow(growth, periodsPerYear).TryPickT0(out var yearGrowth, out _) ? RegisterMath.Subtract(yearGrowth, 1) : XLError.NumberInvalid;
        }

        private static AnyValue Fv(double rate, double numberOfPayments, double pmt, double presentValue, double type)
        {
            return Annuity.GetFutureValue(rate, numberOfPayments, pmt, presentValue, IsStartOfPeriod(type)).ToAnyValue();
        }

        /// <summary>
        /// Is a payment at the start of its period? <c>FV</c>, <c>NPER</c>, <c>PV</c> and <c>RATE</c> read the type as a logical
        /// value. The other functions accept each number except 0.
        /// </summary>
        private static bool IsStartOfPeriod(double type) => !XLMath.IsZeroAsLogical(type);

        private static ScalarValue FvSchedule(CalcContext ctx, double principal, AnyValue schedule)
        {
            var futureValue = principal;
            foreach (var value in ctx.GetNonBlankValues(schedule))
            {
                ctx.ThrowIfCancelled();
                if (!value.TryPickNumberOrBlank(out var rate, out var error))
                    return error;

                futureValue = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(futureValue, RegisterMath.Add(1, rate)));
            }

            // Excel gives 0 for a value that is too large.
            return double.IsFinite(futureValue) ? futureValue : 0d;
        }

        private static AnyValue Ipmt(double rate, double period, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            return Annuity.GetInterestPayment(rate, period, numberOfPayments, presentValue, futureValue, type != 0).ToAnyValue();
        }

        private static AnyValue Irr(CalcContext ctx, AnyValue values, double guess)
        {
            // Excel ignores a text, as in a cell.
            if (values.IsText)
                return InternalRateOfReturn.Find(ctx, new List<double>(), guess).ToAnyValue();

            // Excel returns an error value, but not the error of a cell or of an item of an array.
            if (!TallyNumbers.Default.Tally(ctx, new[] { values }, new Statistical.ValuesState(new List<double>())).TryPickT0(out var state, out var error))
                return values.IsError ? error : XLError.IncompatibleValue;

            return InternalRateOfReturn.Find(ctx, state.Values, guess).ToAnyValue();
        }

        private static ScalarValue IsPmt(CalcContext ctx, double rate, double period, double numberOfPayments, double presentValue)
        {
            if (XLMath.ToZeroIfSubnormal(numberOfPayments) == 0)
                return XLError.DivisionByZero;

            var remaining = RegisterMath.Subtract(period, numberOfPayments);
            return Divide(Multiply(Multiply(presentValue, remaining), rate), numberOfPayments);
        }

        private static AnyValue Mirr(CalcContext ctx, AnyValue values, double financeRate, double reinvestRate)
        {
            if (!TallyNumbers.Default.Tally(ctx, new[] { values }, new Statistical.ValuesState(new List<double>())).TryPickT0(out var state, out var error))
                return error;

            var cashFlows = state.Values;
            if (cashFlows.Count < 2)
                return XLError.DivisionByZero;

            // The payments use the finance rate, the income uses the reinvest rate. Both sums are for the time of the first amount.
            var reinvestGrowth = RegisterMath.Add(1, reinvestRate);
            var payments = new DiscountedSum(RegisterMath.Add(1, financeRate));
            var income = new DiscountedSum(reinvestGrowth);
            XLError? lastError = null;
            foreach (var amount in cashFlows)
            {
                ctx.ThrowIfCancelled();

                // Excel reads all amounts and returns the last error.
                if (amount < 0)
                    payments = AddAmount(payments, amount);
                else
                    income = AddAmount(income, amount);

                payments = GoToNextPeriod(payments);
                income = GoToNextPeriod(income);
            }

            if (lastError is { } cashFlowError)
                return cashFlowError;

            var presentPayments = XLMath.ToZeroIfSubnormal(payments.Sum);
            if (reinvestGrowth == 0 || presentPayments == 0)
                return XLError.DivisionByZero;

            var futureIncome = Multiply(income.Sum, XLMath.ToZeroIfSubnormal(income.Growth));
            if (!double.IsFinite(futureIncome))
                return XLError.NumberInvalid;

            // Without an income, the full amount of the payments is lost and Excel returns -100%. Its documentation has the
            // error #DIV/0! for this case.
            var ratio = Divide(-Divide(futureIncome, reinvestGrowth), presentPayments);
            var lastPeriod = cashFlows.Count - 1;
            if (ratio < 0 && lastPeriod % 2 == 0)
                return XLError.NumberInvalid;

            var root = GetRoot(Math.Abs(ratio), lastPeriod);
            return RegisterMath.Subtract(ratio < 0 ? -root : root, 1);

            DiscountedSum AddAmount(DiscountedSum sum, double amount)
            {
                var next = sum.Add(amount, out var amountError);
                lastError = amountError ?? lastError;
                return next;
            }

            DiscountedSum GoToNextPeriod(DiscountedSum sum)
            {
                var next = sum.GoToNextPeriod();
                if (double.IsFinite(sum.Growth) && !double.IsFinite(next.Growth))
                    lastError = XLError.NumberInvalid;

                return next;
            }

            static double GetRoot(double number, int degree)
            {
                return degree switch
                {
                    1 => number,
                    2 => RegisterMath.Sqrt(number),
                    _ when number == 0 => 0,
                    _ => RegisterMath.Exp(RegisterMath.Multiply(RegisterMath.Divide(1, degree), ElementaryMath.Log(number))),
                };
            }
        }

        private static ScalarValue Nominal(CalcContext ctx, double effectiveRate, double periodsPerYear)
        {
            periodsPerYear = Math.Truncate(periodsPerYear);
            if (effectiveRate <= 0 || periodsPerYear < 1)
                return XLError.NumberInvalid;

            var yearGrowth = RegisterMath.Add(1, effectiveRate);
            return XLMath.Pow(yearGrowth, RegisterMath.Divide(1, periodsPerYear)).TryPickT0(out var growth, out _)
                ? RegisterMath.Multiply(periodsPerYear, RegisterMath.Subtract(growth, 1))
                : XLError.NumberInvalid;
        }

        private static AnyValue Nper(double rate, double pmt, double presentValue, double futureValue, double type)
        {
            if (XLMath.IsZeroAsLogical(rate))
            {
                if (XLMath.ToZeroIfSubnormal(pmt) == 0)
                    return XLError.DivisionByZero;

                return XLMath.ToZeroIfSubnormal(RegisterMath.Divide(-RegisterMath.Add(futureValue, presentValue), pmt));
            }

            // A very small rate has no growth.
            var periodGrowth = RegisterMath.Add(1, rate);
            if (periodGrowth == 1)
                return XLError.DivisionByZero;

            if (periodGrowth <= 0)
                return XLError.NumberInvalid;

            if (IsStartOfPeriod(type))
                pmt = Multiply(pmt, periodGrowth);

            // (1 + rate)^nper = (pmt - fv * rate) / (pv * rate + pmt)
            var divisor = XLMath.ToZeroIfSubnormal(RegisterMath.Add(pmt, Multiply(presentValue, rate)));
            var growth = RegisterMath.Divide(RegisterMath.Subtract(pmt, Multiply(futureValue, rate)), divisor);
            if (!(growth > 0) || !double.IsNormal(growth))
                return XLError.NumberInvalid;

            return RegisterMath.Divide(ElementaryMath.Log(growth), ElementaryMath.Log(periodGrowth));
        }

        private static AnyValue Npv(CalcContext ctx, double rate, AnyValue[] values)
        {
            var growth = RegisterMath.Add(1, rate);
            if (growth == 0)
                return XLError.DivisionByZero;

            if (!TallyNumbers.Default.Tally(ctx, values, new DiscountedSum(growth)).TryPickT0(out var state, out var error))
                return error;

            if (state.Error is { } sumError)
                return sumError;

            // The first amount is at the end of the first period.
            return Divide(state.Sum, growth);
        }

        private static ScalarValue PDuration(CalcContext ctx, double rate, double presentValue, double futureValue)
        {
            if (rate <= 0 || presentValue <= 0 || futureValue <= 0)
                return XLError.NumberInvalid;

            // A very small rate has no growth.
            var growth = RegisterMath.Add(1, rate);
            if (growth == 1)
                return XLError.DivisionByZero;

            return RegisterMath.Divide(RegisterMath.Subtract(ElementaryMath.Log(futureValue), ElementaryMath.Log(presentValue)), ElementaryMath.Log(growth));
        }

        private static AnyValue Pmt(double rate, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            return Annuity.GetPayment(rate, numberOfPayments, presentValue, futureValue, type != 0).ToAnyValue();
        }

        private static AnyValue Ppmt(double rate, double period, double numberOfPayments, double presentValue, double futureValue, double type)
        {
            return Annuity.GetPrincipalPayment(rate, period, numberOfPayments, presentValue, futureValue, type != 0).ToAnyValue();
        }

        private static AnyValue Pv(double rate, double numberOfPayments, double pmt, double futureValue, double type)
        {
            return Annuity.GetPresentValue(rate, numberOfPayments, pmt, futureValue, IsStartOfPeriod(type)).ToAnyValue();
        }

        private static AnyValue Rate(CalcContext ctx, double numberOfPayments, double pmt, double presentValue, double futureValue, double type, double guess)
        {
            return guess > -1
                ? Annuity.FindRate(ctx, numberOfPayments, pmt, presentValue, futureValue, IsStartOfPeriod(type), guess).ToAnyValue()
                : XLError.IncompatibleValue;
        }

        private static ScalarValue Rri(CalcContext ctx, double numberOfPeriods, double presentValue, double futureValue)
        {
            if (numberOfPeriods <= 0)
                return XLError.NumberInvalid;

            if (futureValue == 0)
                return presentValue == 0 ? 0 : -1;

            if (presentValue == 0 || (presentValue < 0) != (futureValue < 0))
                return XLError.NumberInvalid;

            if (double.IsSubnormal(presentValue) || double.IsSubnormal(numberOfPeriods))
                return XLError.DivisionByZero;

            var growth = Divide(futureValue, presentValue);
            if (growth == 0)
                return -1;

            if (numberOfPeriods != 1)
            {
                // Excel does not use the square root for two periods, although POWER does.
                var exponent = RegisterMath.Multiply(RegisterMath.Divide(1, numberOfPeriods), ElementaryMath.Log(growth));
                if (!double.IsFinite(growth) || !double.IsFinite(exponent))
                    return XLError.NumberInvalid;

                growth = RegisterMath.Exp(exponent);
            }

            return RegisterMath.Subtract(growth, 1);
        }

        private static ScalarValue Sln(CalcContext ctx, double cost, double salvage, double life)
        {
            if (XLMath.ToZeroIfSubnormal(life) == 0)
                return XLError.DivisionByZero;

            return XLMath.ToZeroIfSubnormal(RegisterMath.Divide(RegisterMath.Subtract(cost, salvage), life));
        }

        /// <summary>
        /// Excel divides an interval in half until it is short. It does not use the exact root, so the last digits of the
        /// result depend on the guess. The interval also determines which root Excel finds and when it finds none.
        /// </summary>
        private static AnyValue XIrr(CalcContext ctx, AnyValue values, AnyValue dates, double guess)
        {
            if (guess <= -1)
                return XLError.NumberInvalid;

            if (!GetDatedCashFlows(ctx, values, dates, isXnpv: false).TryPickT0(out var cashFlows, out var error))
                return error;

            if (cashFlows.Count == 1)
                return XLError.NoValueAvailable;

            if (!cashFlows.Exists(static x => x.Amount > 0) || !cashFlows.Exists(static x => x.Amount < 0))
                return XLError.NumberInvalid;

            const double defaultStart = 1e-5;
            var start = guess == 0 ? defaultStart : Math.Abs(guess);
            var firstAmount = cashFlows[0].Amount;
            var remainingCalculations = 100;
            double low, high;

            // The interval for a positive rate starts at zero and grows until the present value is small enough.
            if (guess >= 0 && Math.Abs(GetPresentValue(0)) >= Math.Abs(firstAmount))
            {
                (low, high) = (0, start);
                while (true)
                {
                    if (!TryGetNetValue(high, out var value))
                        return XLError.NumberInvalid;

                    if (!IsRateTooLow(value))
                        break;

                    high *= 2;
                }
            }
            else
            {
                // A rate of -1 or less has no present value.
                if (start >= 1 || !TryGetNetValue(-start, out var startValue))
                    return XLError.NumberInvalid;

                (low, high) = IsRateTooLow(startValue) ? (-start, 0d) : (-1d, -start);
            }

            while (true)
            {
                var width = RegisterMath.Subtract(high, low);
                var middle = RegisterMath.Subtract(high, 0.5 * width);
                if (!TryGetNetValue(middle, out var value))
                    return XLError.NumberInvalid;

                // Excel does not check the net value for a positive rate. An interval without a root gives a rate of about 0.
                const double accuracy = 1e-8;
                var isShort = width <= accuracy * (1 + 2 * Math.Abs(middle));
                if (isShort && (middle > 0 || Math.Abs(value) <= 2 * accuracy * Math.Abs(firstAmount)))
                    return XLMath.ToZeroIfSubnormal(middle);

                if (IsRateTooLow(value))
                    low = middle;
                else
                    high = middle;
            }

            // The sign of the net value is opposite to the sign of the first amount. This is never true for a first amount of 0,
            // so Excel gives a rate of about 0 for it.
            bool IsRateTooLow(double netValue) => firstAmount < 0 ? netValue > 0 : firstAmount > 0 && netValue < 0;

            // Excel stops the search after 100 net values.
            bool TryGetNetValue(double rate, out double netValue)
            {
                netValue = RegisterMath.Add(firstAmount, GetPresentValue(rate));
                return remainingCalculations-- > 0 && double.IsFinite(netValue);
            }

            // The present value of all amounts after the first one.
            double GetPresentValue(double rate)
            {
                var growth = RegisterMath.Add(1, rate);
                var sum = 0.0;
                for (var i = 1; i < cashFlows.Count; i++)
                {
                    ctx.ThrowIfCancelled();
                    var (amount, years) = cashFlows[i];
                    if (!XLMath.Pow(growth, years).TryPickT0(out var amountGrowth, out _))
                        return double.NaN;

                    sum = RegisterMath.Add(sum, Divide(amount, amountGrowth));
                }

                return sum;
            }
        }

        private static AnyValue XNpv(CalcContext ctx, double rate, AnyValue values, AnyValue dates)
        {
            // Excel does not accept the rate 0. Its documentation does not say this. The error of a single value or date has
            // priority over the rate.
            if (rate <= 0)
                return GetNumberError(values) ?? GetNumberError(dates) ?? XLError.NumberInvalid;

            if (!GetDatedCashFlows(ctx, values, dates, isXnpv: true).TryPickT0(out var cashFlows, out var error))
                return error;

            var growth = RegisterMath.Add(1, rate);
            var sum = cashFlows.Count > 0 ? cashFlows[0].Amount : 0;
            for (var i = 1; i < cashFlows.Count; i++)
            {
                ctx.ThrowIfCancelled();
                var (amount, years) = cashFlows[i];
                if (!XLMath.Pow(growth, years).TryPickT0(out var amountGrowth, out _))
                    return XLError.NumberInvalid;

                sum = RegisterMath.Add(sum, Divide(amount, amountGrowth));
            }

            return sum;

            XLError? GetNumberError(AnyValue value)
            {
                if (value.TryPickSingleError(ctx, out var singleError))
                    return singleError;

                return !value.IsReference && value.TryPickScalar(out var scalar, out _) && !scalar.ToNumber(ctx).TryPickT0(out _, out singleError)
                    ? singleError
                    : null;
            }
        }

        /// <summary>
        /// Get the cash flows of <c>XIRR</c> and <c>XNPV</c>. A year has 365 days and starts at the first date.
        /// </summary>
        /// <remarks>
        /// <c>XNPV</c> ignores blank cells and cells with a text in the values, but not their dates. <c>XIRR</c> accepts
        /// dates before the first date, although its documentation has the error <c>#NUM!</c> for them.
        /// </remarks>
        private static OneOf<List<(double Amount, double Years)>, XLError> GetDatedCashFlows(CalcContext ctx, AnyValue values, AnyValue dates, bool isXnpv)
        {
            // XIRR uses a blank cell as an amount of 0, so the lists get an item for each cell.
            if (CalcContext.GetItemCount(values) > Array.MaxItems || CalcContext.GetItemCount(dates) > Array.MaxItems)
                return XLError.NumberInvalid;

            var ignoresCells = isXnpv && values.IsReference;
            var amounts = new List<double>();
            foreach (var value in ctx.GetAllValues(values))
            {
                ctx.ThrowIfCancelled();
                if (ignoresCells && (value.IsBlank || value.IsText))
                    continue;

                if (!ToNumber(value).TryPickT0(out var amount, out var error))
                    return error;

                amounts.Add(amount);
            }

            var cashFlows = new List<(double Amount, double Years)>(amounts.Count);
            var firstDate = 0.0;
            foreach (var value in ctx.GetAllValues(dates))
            {
                ctx.ThrowIfCancelled();
                if (!ToNumber(value).TryPickT0(out var date, out var error))
                    return error;

                if (date < 0 || date >= ctx.DateSystemUpperLimit)
                    return XLError.IncompatibleValue;

                date = Math.Truncate(date);
                if (cashFlows.Count == 0)
                {
                    if (isXnpv && date < 1)
                        return XLError.NumberInvalid;

                    firstDate = date;
                }

                if ((isXnpv && date < firstDate) || cashFlows.Count == amounts.Count)
                    return XLError.NumberInvalid;

                cashFlows.Add((amounts[cashFlows.Count], RegisterMath.Divide(date - firstDate, 365)));
            }

            if (cashFlows.Count != amounts.Count)
                return XLError.NumberInvalid;

            return cashFlows;

            OneOf<double, XLError> ToNumber(ScalarValue value)
            {
                return value.IsLogical ? XLError.IncompatibleValue : value.ToNumber(ctx);
            }
        }

        /// <summary>
        /// A product or a quotient that is too small for a double is zero in Excel. See also <see cref="RegisterMath"/>.
        /// </summary>
        private static double Multiply(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

        /// <inheritdoc cref="Multiply"/>
        private static double Divide(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));

        /// <summary>
        /// The sum of the amounts, divided by the growth from the first amount.
        /// </summary>
        /// <param name="PeriodGrowth">The growth of one period.</param>
        private readonly record struct DiscountedSum(double PeriodGrowth) : ITallyState<DiscountedSum>
        {
            internal double Sum { get; private init; }

            /// <summary>
            /// The growth from the first amount to the next one.
            /// </summary>
            internal double Growth { get; private init; } = 1;

            /// <summary>
            /// The first error of an amount. A division by zero replaces a sum that is too large.
            /// </summary>
            internal XLError? Error { get; private init; }

            public DiscountedSum Tally(double number)
            {
                var next = Add(number, out var error);
                if (Error is null || error == XLError.DivisionByZero)
                    next = next with { Error = error ?? Error };

                return next.GoToNextPeriod();
            }

            internal DiscountedSum Add(double amount, out XLError? error)
            {
                error = null;
                var divisor = XLMath.ToZeroIfSubnormal(Growth);
                if (divisor == 0 || !double.IsFinite(divisor))
                {
                    error = XLError.DivisionByZero;
                    return this;
                }

                var presentValue = Divide(amount, divisor);
                if (!double.IsFinite(presentValue))
                {
                    error = XLError.NumberInvalid;
                    return this;
                }

                // Only the amount that makes the sum too large has an error, not the next ones.
                var sum = RegisterMath.Add(Sum, presentValue);
                if (double.IsFinite(Sum) && !double.IsFinite(sum))
                    error = XLError.NumberInvalid;

                return this with { Sum = sum };
            }

            internal DiscountedSum GoToNextPeriod() => this with { Growth = RegisterMath.Multiply(Growth, PeriodGrowth) };
        }
    }
}
