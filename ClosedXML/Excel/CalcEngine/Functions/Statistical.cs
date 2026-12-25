using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Functions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class Statistical
    {
        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("AVEDEV", 1, 255, AveDev, FunctionFlags.Range, AllowRange.All); // Returns the average of the absolute deviations of data points from their mean
            ce.RegisterFunction("AVERAGE", 1, 255, Average, FunctionFlags.Range, AllowRange.All); // Returns the average (arithmetic mean) of the arguments
            ce.RegisterFunction("AVERAGEA", 1, 255, AverageA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("AVERAGEIF", 2, 3, AdaptLastOptional(AverageIf), FunctionFlags.Range, AllowRange.Only, 0, 2); // Returns the average of the cells that meet a criterion
            ce.RegisterFunction("AVERAGEIFS", 3, 255, AdaptIfs(AverageIfs), FunctionFlags.Range, AllowRange.Only, new[] { 0 }.Concat(Enumerable.Range(0, 128).Select(x => x * 2 + 1)).ToArray()); // Returns the average of the cells that meet all criteria
            //BETADIST	Returns the beta cumulative distribution function
            //BETAINV   Returns the inverse of the cumulative distribution function for a specified beta distribution
            ce.RegisterFunction("BINOMDIST", 4, 4, Adapt(BinomDist), FunctionFlags.Scalar); //BINOMDIST	Returns the individual term binomial distribution probability
            ce.RegisterFunction("BINOM.DIST", 4, 4, Adapt(BinomDist), FunctionFlags.Scalar); // In theory more precise BINOMDIST.
            //CHIDIST	Returns the one-tailed probability of the chi-squared distribution
            //CHIINV	Returns the inverse of the one-tailed probability of the chi-squared distribution
            //CHITEST	Returns the test for independence
            //CONFIDENCE	Returns the confidence interval for a population mean
            ce.RegisterFunction("CORREL", 2, 2, Adapt(Correl), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the correlation coefficient between two data sets
            ce.RegisterFunction("COUNT", 1, 255, Count, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("COUNTA", 1, 255, CountA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("COUNTBLANK", 1, 1, Adapt(CountBlank), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("COUNTIF", 2, 2, Adapt((Func<CalcContext, AnyValue, ScalarValue, AnyValue>)CountIf), FunctionFlags.Range, AllowRange.Only, 0);
            ce.RegisterFunction("COUNTIFS", 2, 255, AdaptIfs(CountIfs), FunctionFlags.Range, AllowRange.Only, Enumerable.Range(0, 128).Select(x => x * 2).ToArray());
            ce.RegisterFunction("COVAR", 2, 2, Adapt(Covar), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns covariance, the average of the products of paired deviations
            //CRITBINOM	Returns the smallest value for which the cumulative binomial distribution is less than or equal to a criterion value
            ce.RegisterFunction("DEVSQ", 1, 255, DevSq, FunctionFlags.Range, AllowRange.All); // Returns the sum of squares of deviations
            //EXPONDIST	Returns the exponential distribution
            //FDIST	Returns the F probability distribution
            //FINV	Returns the inverse of the F probability distribution
            ce.RegisterFunction("FISHER", 1, 1, Adapt(Fisher), FunctionFlags.Scalar); // Returns the Fisher transformation
            //FISHERINV	Returns the inverse of the Fisher transformation
            ce.RegisterFunction("FORECAST", 3, 3, Adapt(Forecast), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Except, 0); // Returns a value along a linear trend
            //FREQUENCY	Returns a frequency distribution as a vertical array
            //FTEST	Returns the result of an F-test
            //GAMMADIST	Returns the gamma distribution
            //GAMMAINV	Returns the inverse of the gamma cumulative distribution
            //GAMMALN	Returns the natural logarithm of the gamma function, Γ(x)
            ce.RegisterFunction("GEOMEAN", 1, 255, GeoMean, FunctionFlags.Range, AllowRange.All); // Returns the geometric mean
            //GROWTH	Returns values along an exponential trend
            //HARMEAN	Returns the harmonic mean
            //HYPGEOMDIST	Returns the hypergeometric distribution
            ce.RegisterFunction("INTERCEPT", 2, 2, Adapt(Intercept), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the intercept of the linear regression line
            //KURT	Returns the kurtosis of a data set
            //LARGE	Returns the k-th largest value in a data set
            ce.RegisterFunction("LARGE", 2, 2, Adapt(Large), FunctionFlags.Range, AllowRange.Only, 0);
            //LINEST	Returns the parameters of a linear trend
            //LOGEST	Returns the parameters of an exponential trend
            //LOGINV	Returns the inverse of the lognormal distribution
            //LOGNORMDIST	Returns the cumulative lognormal distribution
            ce.RegisterFunction("MAX", 1, 255, Max, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MAXA", 1, 255, MaxA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MAXIFS", 3, 253, AdaptIfs(MaxIfs), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, new[] { 0 }.Concat(Enumerable.Range(0, 126).Select(x => x * 2 + 1)).ToArray()); // Returns the largest number of the cells that meet all criteria
            ce.RegisterFunction("MEDIAN", 1, 255, Median, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MIN", 1, 255, Min, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MINA", 1, 255, MinA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MINIFS", 3, 253, AdaptIfs(MinIfs), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, new[] { 0 }.Concat(Enumerable.Range(0, 126).Select(x => x * 2 + 1)).ToArray()); // Returns the smallest number of the cells that meet all criteria
            ce.RegisterFunction("MODE", 1, 255, Mode, FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the most common value in a data set
            //NEGBINOMDIST	Returns the negative binomial distribution
            ce.RegisterFunction("NORMDIST", 4, 4, Adapt(NormDist), FunctionFlags.Scalar); // Returns the normal cumulative distribution
            ce.RegisterFunction("NORMINV", 3, 3, Adapt(NormInv), FunctionFlags.Scalar); // Returns the inverse of the normal cumulative distribution
            ce.RegisterFunction("NORMSDIST", 1, 1, Adapt(NormSDist), FunctionFlags.Scalar); // Returns the standard normal cumulative distribution
            ce.RegisterFunction("NORMSINV", 1, 1, Adapt(NormSInv), FunctionFlags.Scalar); // Returns the inverse of the standard normal cumulative distribution
            ce.RegisterFunction("PEARSON", 2, 2, Adapt(Pearson), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the Pearson product moment correlation coefficient
            ce.RegisterFunction("PERCENTILE", 2, 2, Adapt(Percentile), FunctionFlags.Range, AllowRange.Only, 0); // Returns the k-th percentile of values in a range
            //PERCENTRANK	Returns the percentage rank of a value in a data set
            //PERMUT	Returns the number of permutations for a given number of objects
            ce.RegisterFunction("POISSON", 3, 3, Adapt(Poisson), FunctionFlags.Scalar); // Returns the Poisson distribution
            //PROB	Returns the probability that values in a range are between two limits
            ce.RegisterFunction("QUARTILE", 2, 2, Adapt(Quartile), FunctionFlags.Range, AllowRange.Only, 0); // Returns the quartile of a data set
            ce.RegisterFunction("RANK", 2, 3, AdaptRank(Rank), FunctionFlags.Range, AllowRange.Only, 1); // Returns the rank of a number in a list of numbers
            ce.RegisterFunction("RSQ", 2, 2, Adapt(Rsq), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the square of the Pearson product moment correlation coefficient
            //SKEW	Returns the skewness of a distribution
            ce.RegisterFunction("SLOPE", 2, 2, Adapt(Slope), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the slope of the linear regression line
            ce.RegisterFunction("SMALL", 2, 2, Adapt(Small), FunctionFlags.Range, AllowRange.Only, 0); // Returns the k-th smallest value in a data set
            //STANDARDIZE	Returns a normalized value
            ce.RegisterFunction("STDEV", 1, 255, StDev, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEVA", 1, 255, StDevA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEVP", 1, 255, StDevP, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEVPA", 1, 255, StDevPA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEV.S", 1, 255, StDev, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEV.P", 1, 255, StDevP, FunctionFlags.Range, AllowRange.All);
            //STEYX	Returns the standard error of the predicted y-value for each x in the regression
            //TDIST	Returns the Student's t-distribution
            //TINV	Returns the inverse of the Student's t-distribution
            //TREND	Returns values along a linear trend
            //TRIMMEAN	Returns the mean of the interior of a data set
            //TTEST	Returns the probability associated with a Student's t-test
            ce.RegisterFunction("VAR", 1, 255, Var, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VARA", 1, 255, VarA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VARP", 1, 255, VarP, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VARPA", 1, 255, VarPA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VAR.S", 1, 255, Var, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VAR.P", 1, 255, VarP, FunctionFlags.Range, AllowRange.All);
            //WEIBULL	Returns the Weibull distribution
            //ZTEST	Returns the one-tailed probability-value of a z-test
        }

        private static AnyValue AveDev(CalcContext ctx, Span<AnyValue> args)
        {
            if (!TallyNumbers.Default.Tally(ctx, args, new SumState(0.0, 0)).TryPickT0(out var sumState, out var sumError))
                return sumError;

            if (sumState.Count == 0)
                return XLError.NumberInvalid;

            var mean = sumState.Sum / sumState.Count;
            if (!TallyNumbers.Default.Tally(ctx, args, new AbsDiffState(0.0, mean)).TryPickT0(out var absDiff, out var error))
                return error;

            return absDiff.Sum / sumState.Count;
        }

        private static AnyValue Average(CalcContext ctx, Span<AnyValue> args)
        {
            return Average(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Average(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (args.Length < 1)
                return XLError.IncompatibleValue;

            if (!tally.Tally(ctx, args, new SumState()).TryPickT0(out var state, out var error))
                return error;

            if (state.Count == 0)
                return XLError.DivisionByZero;

            return state.Sum / state.Count;
        }

        private static AnyValue AverageA(CalcContext ctx, Span<AnyValue> args)
        {
            return Average(ctx, args, TallyAll.WithArrayText);
        }

        private static AnyValue AverageIf(CalcContext ctx, AnyValue range, ScalarValue selectionCriteria, AnyValue averageRange)
        {
            // Average range is optional. If not specified, use the range as the average range.
            if (averageRange.IsBlank)
                averageRange = range;

            // Excel doesn't support anything but area in the syntax, but we need to deal with it somehow.
            if (!range.TryPickArea(out var area, out var areaError))
                return areaError;

            if (!averageRange.TryPickArea(out _, out var averageAreaError))
                return averageAreaError;

            var tally = new TallyCriteria();
            tally.Add(area, Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider));
            return Average(ctx, new[] { averageRange }, tally);
        }

        private static AnyValue AverageIfs(CalcContext ctx, AnyValue averageRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            return CreateTally(ctx, averageRange, criteriaRanges).TryPickT0(out var tally, out var error)
                ? Average(ctx, new[] { averageRange }, tally)
                : error;
        }

        /// <summary>
        /// Create a tally of a range with one or more criteria, e.g. for <c>AVERAGEIFS</c>.
        /// </summary>
        private static OneOf<TallyCriteria, XLError> CreateTally(CalcContext ctx, AnyValue tallyRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            if (!tallyRange.TryPickArea(out var tallyArea, out var tallyAreaError))
                return tallyAreaError;

            var tally = new TallyCriteria();
            foreach (var (selectionRange, selectionCriteria) in criteriaRanges)
            {
                if (!selectionRange.TryPickArea(out var selectionArea, out var selectionAreaError))
                    return selectionAreaError;

                // All areas must have same size, that is different
                // from AVERAGEIF where areas can have different size.
                if (tallyArea.RowSpan != selectionArea.RowSpan ||
                    tallyArea.ColumnSpan != selectionArea.ColumnSpan)
                    return XLError.IncompatibleValue;

                tally.Add(selectionArea, Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider));
            }

            return tally;
        }

        private static AnyValue BinomDist(CalcContext ctx, double numberSuccesses, double numberTrials, double successProbability, bool cumulativeFlag)
        {
            if (successProbability is < 0 or > 1)
                return XLError.NumberInvalid;

            if (numberSuccesses < 0 || numberTrials < 0 || numberTrials >= int.MaxValue)
                return XLError.NumberInvalid;

            var x = Math.Floor(numberSuccesses);
            var n = Math.Floor(numberTrials);
            var p = successProbability;
            if (x > n)
                return XLError.NumberInvalid;

            if (!cumulativeFlag)
                return BinomDist(ctx, x, n, p);

            // Sum only the terms that can change the result. The other ones are more than 40 standard deviations away
            // from the mean. If the last term is before the mean, the distance is from the last term.
            var mean = n * p;
            var distance = 40 * (Math.Sqrt(mean * (1 - p)) + 1);
            var first = Math.Max(0, Math.Floor(Math.Min(x, mean) - distance));
            var last = Math.Min(x, Math.Ceiling(mean + distance));
            var cdf = 0d;
            for (var y = first; y <= last; ++y)
            {
                ctx.ThrowIfCancelled();
                cdf += BinomDist(ctx, y, n, p);
            }

            return Math.Min(cdf, 1);
        }

        private static double BinomDist(CalcContext ctx, double x, double n, double p)
        {
            if (p == 0)
                return x == 0 ? 1 : 0;

            if (p == 1)
                return x == n ? 1 : 0;

            if (x == 0)
                return Math.Exp(n * XLMath.LogOnePlus(-p));

            if (x == n)
                return Math.Exp(n * Math.Log(p));

            // The product is exact enough only if each factor is a normal number. All numbers of combinations up to
            // C(1029,514)=1.4E+308 fit into a double. A power that is too small has few digits or is zero.
            const int maxTrialsOfProduct = 1029;
            const double minNormalNumber = 2.2250738585072014E-308;
            var failures = n - x;
            if (n <= maxTrialsOfProduct)
            {
                var successPower = Math.Pow(p, x);
                var failurePower = Math.Pow(1 - p, failures);
                if (successPower >= minNormalNumber && failurePower >= minNormalNumber)
                    return XLMath.Combin(ctx, n, x) * successPower * failurePower;
            }

            // Use the method of Catherine Loader (Fast and Accurate Computation of Binomial Probabilities). It has no
            // large intermediate values that cancel out.
            var exponent = XLMath.StirlingError(n) - XLMath.StirlingError(x) - XLMath.StirlingError(failures)
                           - Deviance(x, n * p) - Deviance(failures, n * (1 - p));
            return Math.Exp(exponent) * Math.Sqrt(n / (2 * Math.PI * x * failures));

            // The value x*ln(x/mean)+mean-x.
            static double Deviance(double x, double mean)
            {
                var difference = x - mean;
                if (Math.Abs(difference) >= 0.1 * (x + mean))
                    return x * Math.Log(x / mean) - difference;

                // The terms cancel out near the mean, so use the series.
                var ratio = difference / (x + mean);
                var sum = difference * ratio;
                var term = 2 * x * ratio;

                // Each term is less than 1% of the term before it, so the sum is exact long before the last step.
                for (var i = 3; i < 100; i += 2)
                {
                    term *= ratio * ratio;
                    var nextSum = sum + term / i;
                    if (nextSum == sum)
                        break;

                    sum = nextSum;
                }

                return sum;
            }
        }

        private static AnyValue Correl(CalcContext ctx, Array[] arrays)
        {
            // CORREL and PEARSON have a different error for lists without a number.
            return GetCorrelation(ctx, arrays, XLError.DivisionByZero);
        }

        private static AnyValue Pearson(CalcContext ctx, Array[] arrays)
        {
            return GetCorrelation(ctx, arrays, XLError.NoValueAvailable);
        }

        private static AnyValue GetCorrelation(CalcContext ctx, Array[] arrays, XLError emptyError)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count == 0)
                return emptyError;

            // A list without a variance has no correlation.
            if (sample.SquareDiff1 == 0 || sample.SquareDiff2 == 0)
                return XLError.DivisionByZero;

            return sample.ProductDiff / Math.Sqrt(sample.SquareDiff1) / Math.Sqrt(sample.SquareDiff2);
        }

        private static AnyValue Count(CalcContext ctx, Span<AnyValue> args)
        {
            return Count(ctx, args, TallyNumbers.IgnoreErrors);
        }

        internal static AnyValue Count(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (args.Length < 1)
                return XLError.IncompatibleValue;

            var result = tally.Tally(ctx, args, new CountState(0));
            if (!result.TryPickT0(out var state, out var error))
                return error;

            return state.Count;
        }

        private static AnyValue CountA(CalcContext ctx, Span<AnyValue> args)
        {
            return Count(ctx, args, TallyAll.IncludeErrors);
        }

        private static AnyValue CountBlank(CalcContext ctx, AnyValue arg)
        {
            if (!arg.TryPickArea(out var area, out var error))
                return error;

            // To be efficient for cases like whole sheet with only few values, calculate
            // the blank count as number of total area size without non-blank cells.
            var nonBlankCount = 0L;
            foreach (var value in ctx.GetNonBlankValues(new Reference(area)))
            {
                ctx.ThrowIfCancelled();
                if (!value.IsBlank && !(value.IsText && value.GetText().Length == 0))
                    nonBlankCount++;
            }

            return area.Size - nonBlankCount;
        }

        private static AnyValue CountIf(CalcContext ctx, AnyValue countRange, ScalarValue selectionCriteria)
        {
            // Excel doesn't support anything but area in the syntax, but we need to deal with it somehow.
            if (!countRange.TryPickArea(out var countArea, out var areaError))
                return areaError;

            var tally = new TallyCriteria(static _ => 1);
            var criteria = Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider);
            tally.Add(countArea, criteria);

            // TallyCriteria only sums up the value.
            var result = tally.Tally(ctx, new[] { countRange }, new CountState(0));
            if (!result.TryPickT0(out var state, out var error))
                return error;

            return state.Count;
        }

        private static AnyValue CountIfs(CalcContext ctx, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            if (!criteriaRanges[0].Range.TryPickArea(out var countArea, out var areaError))
                return areaError;

            var tally = new TallyCriteria(static _ => 1);
            foreach (var (selectionRange, selectionCriteria) in criteriaRanges)
            {
                var criteria = Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider);
                if (!selectionRange.TryPickArea(out var selectionArea, out var selectionAreaError))
                    return selectionAreaError;

                // All areas must have same size.
                if (countArea.RowSpan != selectionArea.RowSpan ||
                    countArea.ColumnSpan != selectionArea.ColumnSpan)
                    return XLError.IncompatibleValue;

                tally.Add(selectionArea, criteria);
            }

            // The values in the range aren't used, so just use first area
            var result = tally.Tally(ctx, new[] { criteriaRanges[0].Range }, new CountState(0));
            if (!result.TryPickT0(out var state, out var error))
                return error;

            return state.Count;
        }

        private static AnyValue Covar(CalcContext ctx, Array[] arrays)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count == 0)
                return XLError.DivisionByZero;

            return sample.ProductDiff / sample.Count;
        }

        private static AnyValue DevSq(CalcContext ctx, Span<AnyValue> args)
        {
            var result = GetSquareDiffSum(ctx, args, TallyNumbers.Default);
            if (!result.TryPickT0(out var squareDiff, out var error))
                return error;

            // An outlier, most others return #DIV/0! when they can't calculate mean.
            if (squareDiff.Count == 0)
                return XLError.NumberInvalid;

            return squareDiff.Sum;
        }

        private static ScalarValue Fisher(CalcContext ctx, double x)
        {
            if (x is <= -1 or >= 1)
                return XLError.NumberInvalid;

            return 0.5 * Math.Log((1 + x) / (1 - x));
        }

        private static AnyValue Forecast(CalcContext ctx, double x, AnyValue knownY, AnyValue knownX)
        {
            if (!GetRegression(ctx, ToArray(ctx, knownY), ToArray(ctx, knownX)).TryPickT0(out var line, out var error))
                return error;

            // Use the means, not the intercept. The intercept can lose precision when x is far from 0.
            return line.MeanY + line.Slope * (x - line.MeanX);
        }

        private static AnyValue GeoMean(CalcContext ctx, Span<AnyValue> args)
        {
            // Rather than interrupting a cycle early, just add it all
            // go through all values anyway. I don't want to code same
            // loop 1000 times and non-positive numbers will be rare.
            var tally = TallyNumbers.Default.Tally(ctx, args, new LogSumState(0.0, 0));
            if (!tally.TryPickT0(out var geoMean, out var error))
                return error;

            if (geoMean.Count == 0)
                return XLError.NumberInvalid;

            // Some value was negative or zero. NaN plus whatever is NaN, infinity
            // plus whatever is also infinity.
            if (double.IsInfinity(geoMean.LogSum) || double.IsNaN(geoMean.LogSum))
                return XLError.NumberInvalid;

            return Math.Exp(geoMean.LogSum / geoMean.Count);
        }

        private static AnyValue Intercept(CalcContext ctx, Array[] arrays)
        {
            if (!GetRegression(ctx, arrays[0], arrays[1]).TryPickT0(out var line, out var error))
                return error;

            return line.MeanY - line.Slope * line.MeanX;
        }

        private static AnyValue Max(CalcContext ctx, Span<AnyValue> args)
        {
            return Max(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Max(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            var result = tally.Tally(ctx, args, new MaxState());
            if (!result.TryPickT0(out var state, out var error))
                return error;

            if (!state.HasValues)
                return 0;

            return state.Max;
        }

        private static AnyValue MaxA(CalcContext ctx, Span<AnyValue> args)
        {
            return Max(ctx, args, TallyAll.Default);
        }

        private static AnyValue MaxIfs(CalcContext ctx, AnyValue maxRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            return CreateTally(ctx, maxRange, criteriaRanges).TryPickT0(out var tally, out var error)
                ? Max(ctx, new[] { maxRange }, tally)
                : error;
        }

        private static AnyValue Median(CalcContext ctx, Span<AnyValue> args)
        {
            // There is a better median algorithm that uses two heaps, but NetFx
            // doesn't have heap structure.
            var result = TallyNumbers.Default.Tally(ctx, args, new ValuesState(new List<double>()));
            if (!result.TryPickT0(out var state, out var error))
                return error;

            var allNumbers = state.Values;
            if (allNumbers.Count == 0)
                return XLError.NumberInvalid;

            allNumbers.Sort();

            var halfIndex = allNumbers.Count / 2;
            var hasEvenCount = allNumbers.Count % 2 == 0;
            if (hasEvenCount)
                return (allNumbers[halfIndex - 1] + allNumbers[halfIndex]) / 2;

            return allNumbers[halfIndex];
        }

        private static AnyValue Min(CalcContext ctx, Span<AnyValue> args)
        {
            return Min(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Min(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            var result = tally.Tally(ctx, args, new MinState());

            if (!result.TryPickT0(out var state, out var error))
                return error;

            // Not even one non-ignored value found, return 0.
            if (!state.HasValues)
                return 0;

            return state.Min;
        }

        private static AnyValue MinA(CalcContext ctx, Span<AnyValue> args)
        {
            return Min(ctx, args, TallyAll.Default);
        }

        private static AnyValue MinIfs(CalcContext ctx, AnyValue minRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            return CreateTally(ctx, minRange, criteriaRanges).TryPickT0(out var tally, out var error)
                ? Min(ctx, new[] { minRange }, tally)
                : error;
        }

        private static AnyValue Mode(CalcContext ctx, Span<AnyValue> args)
        {
            var numbers = new List<double>();
            foreach (var arg in args)
            {
                // Scalar values and single cell references must be numbers. Arrays and areas skip non-numbers.
                IEnumerable<ScalarValue> values;
                bool mustBeNumber;
                if (arg.TryPickScalar(out var scalar, out var collection))
                {
                    values = [scalar];
                    mustBeNumber = true;
                }
                else if (collection.TryPickT0(out var array, out var reference))
                {
                    values = array;
                    mustBeNumber = false;
                }
                else if (reference.TryGetSingleCellValue(out var cellValue, ctx))
                {
                    values = [cellValue];
                    mustBeNumber = true;
                }
                else
                {
                    values = ctx.GetNonBlankValues(reference);
                    mustBeNumber = false;
                }

                foreach (var value in values)
                {
                    ctx.ThrowIfCancelled();
                    if (value.TryPickError(out var error))
                        return error;

                    if (value.TryPickNumber(out var number))
                        numbers.Add(number);
                    else if (mustBeNumber)
                        return XLError.IncompatibleValue;
                }
            }

            var counts = new Dictionary<double, int>();
            foreach (var number in numbers)
                counts[number] = counts.TryGetValue(number, out var count) ? count + 1 : 1;

            // The first number with the most occurrences.
            var mode = 0d;
            var maxCount = 1;
            foreach (var number in numbers)
            {
                if (counts[number] > maxCount)
                {
                    mode = number;
                    maxCount = counts[number];
                }
            }

            if (maxCount == 1)
                return XLError.NoValueAvailable;

            return mode;
        }

        private static AnyValue NormDist(CalcContext ctx, double x, double mean, double standardDeviation, bool cumulative)
        {
            if (standardDeviation <= 0)
                return XLError.NumberInvalid;

            var z = (x - mean) / standardDeviation;
            return cumulative
                ? NormalDistribution.Cumulative(z)
                : NormalDistribution.Density(z) / standardDeviation;
        }

        private static ScalarValue NormInv(CalcContext ctx, double probability, double mean, double standardDeviation)
        {
            if (probability is <= 0 or >= 1 || standardDeviation <= 0)
                return XLError.NumberInvalid;

            return mean + standardDeviation * NormalDistribution.Inverse(probability);
        }

        private static ScalarValue NormSDist(CalcContext ctx, double z)
        {
            return NormalDistribution.Cumulative(z);
        }

        private static ScalarValue NormSInv(CalcContext ctx, double probability)
        {
            return NormInv(ctx, probability, 0, 1);
        }

        private static AnyValue Percentile(CalcContext ctx, AnyValue arrayParam, double k)
        {
            if (k is < 0 or > 1)
                return XLError.NumberInvalid;

            if (!TallyNumbers.Default.Tally(ctx, new[] { arrayParam }, new ValuesState(new List<double>())).TryPickT0(out var state, out var error))
                return error;

            var numbers = state.Values;
            if (numbers.Count == 0)
                return XLError.NumberInvalid;

            numbers.Sort();

            var position = k * (numbers.Count - 1);
            var index = (int)position;
            var number = numbers[index];

            // Don't interpolate at an exact position. The last number has no next number.
            var fraction = position - index;
            return fraction == 0 ? number : number + fraction * (numbers[index + 1] - number);
        }

        private static ScalarValue Poisson(CalcContext ctx, double x, double mean, bool cumulative)
        {
            x = Math.Truncate(x);
            if (x < 0 || mean < 0)
                return XLError.NumberInvalid;

            // Calculate terms mean^k * e^-mean / k! in log space, e^-mean underflows for a large mean.
            var logMean = Math.Log(mean);
            var logTerm = -mean;
            var term = Math.Exp(logTerm);
            var sum = term;
            // The loop has up to x steps, so it is slow when both x and mean are huge (~1e9). A log-gamma helper would remove it.
            for (var k = 1d; k <= x; ++k)
            {
                ctx.ThrowIfCancelled();
                logTerm += logMean - Math.Log(k);
                term = Math.Exp(logTerm);
                sum += term;

                // Terms after the mean only decrease, stop once they can't change the result.
                if (k > mean && (cumulative ? term < sum * 1e-17 : term == 0))
                    break;
            }

            return cumulative ? sum : term;
        }

        private static AnyValue Quartile(CalcContext ctx, AnyValue arrayParam, double quart)
        {
            return Percentile(ctx, arrayParam, Math.Truncate(quart) / 4);
        }

        private static AnyValue Rank(CalcContext ctx, double number, AnyValue numbers, bool ascending)
        {
            // Excel accepts only a reference in the syntax.
            if (!numbers.TryPickReference(out var reference, out var referenceError))
                return referenceError;

            var found = false;
            var rank = 1;
            foreach (var value in ctx.GetNonBlankValues(reference))
            {
                ctx.ThrowIfCancelled();
                if (value.TryPickError(out var error))
                    return error;

                if (!value.TryPickNumber(out var other))
                    continue;

                if (other == number)
                    found = true;
                else if (ascending ? other < number : other > number)
                    rank++;
            }

            return found ? rank : XLError.NoValueAvailable;
        }

        private static AnyValue Rsq(CalcContext ctx, Array[] arrays)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count == 0)
                return XLError.NoValueAvailable;

            if (sample.SquareDiff1 == 0 || sample.SquareDiff2 == 0)
                return XLError.DivisionByZero;

            return sample.ProductDiff / sample.SquareDiff1 * (sample.ProductDiff / sample.SquareDiff2);
        }

        private static AnyValue Slope(CalcContext ctx, Array[] arrays)
        {
            if (!GetRegression(ctx, arrays[0], arrays[1]).TryPickT0(out var line, out var error))
                return error;

            return line.Slope;
        }

        private static AnyValue StDev(CalcContext ctx, Span<AnyValue> args)
        {
            return StDev(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue StDev(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
                return error;

            if (squareDiff.Count <= 1)
                return XLError.DivisionByZero;

            return Math.Sqrt(squareDiff.Sum / (squareDiff.Count - 1));
        }

        private static AnyValue StDevA(CalcContext ctx, Span<AnyValue> args)
        {
            return StDev(ctx, args, TallyAll.Default);
        }

        private static AnyValue StDevP(CalcContext ctx, Span<AnyValue> args)
        {
            return StDevP(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue StDevP(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
                return error;

            if (squareDiff.Count < 1)
                return XLError.DivisionByZero;

            return Math.Sqrt(squareDiff.Sum / squareDiff.Count);
        }

        private static AnyValue StDevPA(CalcContext ctx, Span<AnyValue> args)
        {
            return StDevP(ctx, args, TallyAll.Default);
        }

        private static AnyValue Var(CalcContext ctx, Span<AnyValue> args)
        {
            return Var(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Var(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
                return error;

            if (squareDiff.Count <= 1)
                return XLError.DivisionByZero;

            return squareDiff.Sum / (squareDiff.Count - 1);
        }

        private static AnyValue VarA(CalcContext ctx, Span<AnyValue> args)
        {
            return Var(ctx, args, TallyAll.Default);
        }

        private static AnyValue VarP(CalcContext ctx, Span<AnyValue> args)
        {
            return VarP(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue VarP(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!GetSquareDiffSum(ctx, args, tally).TryPickT0(out var squareDiff, out var error))
                return error;

            if (squareDiff.Count < 1)
                return XLError.DivisionByZero;

            return squareDiff.Sum / squareDiff.Count;
        }

        private static AnyValue VarPA(CalcContext ctx, Span<AnyValue> args)
        {
            return VarP(ctx, args, TallyAll.Default);
        }

        private static AnyValue Large(CalcContext ctx, AnyValue arrayParam, double kParam)
        {
            return KthNumber(ctx, arrayParam, kParam, largest: true);
        }

        private static AnyValue Small(CalcContext ctx, AnyValue arrayParam, double kParam)
        {
            return KthNumber(ctx, arrayParam, kParam, largest: false);
        }

        private static AnyValue KthNumber(CalcContext ctx, AnyValue arrayParam, double kParam, bool largest)
        {
            if (kParam < 1)
                return XLError.NumberInvalid;

            var k = (int)Math.Ceiling(kParam);

            IEnumerable<ScalarValue> values;
            long size;
            if (arrayParam.TryPickScalar(out var scalar, out var collection))
            {
                if (!scalar.ToNumber(ctx.Culture, ctx.TimeProvider).TryPickT0(out var number, out var error))
                    return error;

                values = [number];
                size = 1;
            }
            else if (collection.TryPickT0(out var array, out var reference))
            {
                values = array;
                size = (long)array.Width * array.Height;
            }
            else
            {
                values = ctx.GetNonBlankValues(reference);
                size = reference.NumberOfCells;
            }

            // Pre-allocate array to reduce allocations during doubling of buffer. A large area is mostly blank.
            const int maxInitialSize = 1024;
            var total = ctx.AllocateArray<double>((int)Math.Min(size, maxInitialSize));
            var count = 0;
            foreach (var value in values)
            {
                ctx.ThrowIfCancelled();
                if (value.IsError)
                    return value.GetError();

                if (!value.IsNumber)
                    continue;

                if (count == total.Length)
                {
                    var larger = ctx.AllocateArray<double>((int)Math.Min(size, Math.Min(2L * count, System.Array.MaxLength)));
                    total.AsSpan().CopyTo(larger);
                    total = larger;
                }

                total[count++] = value.GetNumber();
            }

            if (k > count)
                return XLError.NumberInvalid;

            System.Array.Sort(total, 0, count);

            return largest ? total[count - k] : total[k - 1];
        }

        /// <summary>
        /// Calculate <c>SUM((x_i - mean_x)^2)</c> and number of samples. This method uses two-pass algorithm.
        /// There are several one-pass algorithms, but they are not numerically stable. In this case, accuracy
        /// takes precedence (plus VAR/STDEV are not a very frequently used function). Excel might have used
        /// those one-pass formulas in the past (see <em>Statistical flaws in Excel</em>), but doesn't seem to
        /// be using them anymore.
        /// </summary>
        private static OneOf<SquareDiff, XLError> GetSquareDiffSum(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!tally.Tally(ctx, args, new SumState(0.0, 0)).TryPickT0(out var sumState, out var sumError))
                return sumError;

            if (sumState.Count == 0)
                return new SquareDiff(0.0, 0, double.NaN);

            var sampleMean = sumState.Sum / sumState.Count;

            // Calculate sum of squares of deviations from sample mean
            var initialSquareDiffState = new SquareDiff(Sum: 0.0, Count: 0, SampleMean: sampleMean);
            var result = tally.Tally(ctx, args, initialSquareDiffState);

            if (!result.TryPickT0(out var squareDiff, out var error))
                return error;

            return squareDiff;
        }

        private static Array ToArray(CalcContext ctx, AnyValue value)
        {
            return value.TryPickSingleOrMultiValue(out var scalar, out var array, ctx)
                ? new ScalarArray(scalar, 1, 1)
                : array;
        }

        /// <summary>
        /// Get the linear regression line through the points of two arrays.
        /// </summary>
        private static OneOf<RegressionLine, XLError> GetRegression(CalcContext ctx, Array knownY, Array knownX)
        {
            if (!PairedSample.Create(ctx, knownY, knownX).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count == 0)
                return XLError.NoValueAvailable;

            if (sample.SquareDiff2 == 0)
                return XLError.DivisionByZero;

            return new RegressionLine(sample.ProductDiff / sample.SquareDiff2, MeanY: sample.Mean1, MeanX: sample.Mean2);
        }

        private readonly record struct RegressionLine(double Slope, double MeanY, double MeanX);

        /// <summary>
        /// The sums of two lists of numbers, where the numbers at the same position are a pair.
        /// </summary>
        /// <param name="Count">Number of pairs.</param>
        /// <param name="Mean1">Mean of the first list.</param>
        /// <param name="Mean2">Mean of the second list.</param>
        /// <param name="SquareDiff1"><c>SUM((x_i - mean_x)^2)</c> of the first list. It is exactly 0 when all numbers are equal.</param>
        /// <param name="SquareDiff2"><c>SUM((x_i - mean_x)^2)</c> of the second list. It is exactly 0 when all numbers are equal.</param>
        /// <param name="ProductDiff"><c>SUM((x_i - mean_x) * (y_i - mean_y))</c>.</param>
        private readonly record struct PairedSample(int Count, double Mean1, double Mean2, double SquareDiff1, double SquareDiff2, double ProductDiff)
        {
            /// <summary>
            /// Create a sample from two arrays. The arrays can have a different shape, but must have the same number
            /// of values. A pair with a non-number is skipped.
            /// </summary>
            internal static OneOf<PairedSample, XLError> Create(CalcContext ctx, Array array1, Array array2)
            {
                var size = (long)array1.Width * array1.Height;
                if (size != (long)array2.Width * array2.Height)
                {
                    // An argument that is an error has a priority over a different size.
                    if (size == 1 && array1[0, 0].TryPickError(out var argumentError1))
                        return argumentError1;

                    if ((long)array2.Width * array2.Height == 1 && array2[0, 0].TryPickError(out var argumentError2))
                        return argumentError2;

                    return XLError.NoValueAvailable;
                }

                var pairs = new List<(double Number1, double Number2)>();
                XLError? error2 = null;
                for (var i = 0L; i < size; ++i)
                {
                    ctx.ThrowIfCancelled();
                    var value1 = array1[(int)(i / array1.Width), (int)(i % array1.Width)];
                    var value2 = array2[(int)(i / array2.Width), (int)(i % array2.Width)];

                    // An error of the first array has a priority over an error of the second array.
                    if (value1.TryPickError(out var error1))
                        return error1;

                    if (value2.TryPickError(out var currentError2))
                        error2 ??= currentError2;

                    if (value1.TryPickNumber(out var number1) && value2.TryPickNumber(out var number2))
                        pairs.Add((number1, number2));
                }

                if (error2 is not null)
                    return error2.Value;

                if (pairs.Count == 0)
                    return default(PairedSample);

                var (sum1, sum2) = (0d, 0d);
                foreach (var (number1, number2) in pairs)
                {
                    sum1 += number1;
                    sum2 += number2;
                }

                // The mean of equal numbers can differ from the numbers in the last digit. Use the number itself,
                // so the sum of squares is 0 and not a very small number.
                var (first1, first2) = pairs[0];
                var mean1 = pairs.TrueForAll(pair => pair.Number1 == first1) ? first1 : sum1 / pairs.Count;
                var mean2 = pairs.TrueForAll(pair => pair.Number2 == first2) ? first2 : sum2 / pairs.Count;

                var (squareDiff1, squareDiff2, productDiff) = (0d, 0d, 0d);
                foreach (var (number1, number2) in pairs)
                {
                    var diff1 = number1 - mean1;
                    var diff2 = number2 - mean2;
                    squareDiff1 += diff1 * diff1;
                    squareDiff2 += diff2 * diff2;
                    productDiff += diff1 * diff2;
                }

                return new PairedSample(pairs.Count, mean1, mean2, squareDiff1, squareDiff2, productDiff);
            }
        }

        private readonly record struct SumState(double Sum, int Count) : ITallyState<SumState>
        {
            public SumState Tally(double number) => new(Sum + number, Count + 1);
        }

        private readonly record struct SquareDiff(double Sum, int Count, double SampleMean) : ITallyState<SquareDiff>
        {
            public SquareDiff Tally(double sampleValue)
            {
                var diff = sampleValue - SampleMean;
                var sum = Sum + diff * diff;
                return new SquareDiff(sum, Count + 1, SampleMean);
            }
        }

        private readonly record struct AbsDiffState(double Sum, double Mean) : ITallyState<AbsDiffState>
        {
            public AbsDiffState Tally(double number) => new(Sum + Math.Abs(number - Mean), Mean);
        }

        private readonly record struct MinState(double Min, bool HasValues) : ITallyState<MinState>
        {
            public MinState() : this(double.MaxValue, false)
            {
            }

            public MinState Tally(double number) => new(Math.Min(Min, number), true);
        }

        private readonly record struct MaxState(double Max, bool HasValues) : ITallyState<MaxState>
        {
            public MaxState() : this(double.MinValue, false)
            {
            }

            public MaxState Tally(double number) => new(Math.Max(Max, number), true);
        }

        private readonly record struct LogSumState(double LogSum, int Count) : ITallyState<LogSumState>
        {
            public LogSumState Tally(double number)
            {
                var logSum = LogSum + Math.Log(number);
                return new(logSum, Count + 1);
            }
        }

        internal readonly record struct ValuesState(List<double> Values) : ITallyState<ValuesState>
        {
            public ValuesState Tally(double number)
            {
                Values.Add(number);
                return new ValuesState(Values);
            }
        }

        private readonly record struct CountState(int Count) : ITallyState<CountState>
        {
            public CountState Tally(double number) => new(Count + 1);
        }
    }
}
