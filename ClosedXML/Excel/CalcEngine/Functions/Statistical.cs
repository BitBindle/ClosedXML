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
            ce.RegisterFunction("BINOMDIST", 4, 4, Adapt(BinomDist), FunctionFlags.Scalar); //BINOMDIST	Returns the individual term binomial distribution probability
            ce.RegisterFunction("BINOM.DIST", 4, 4, Adapt(BinomDist), FunctionFlags.Scalar); // In theory more precise BINOMDIST.
            ce.RegisterFunction("BINOM.DIST.RANGE", 3, 4, AdaptLastOptional(BinomDistRange), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the probability of a number of successes in a range
            ce.RegisterFunction("BINOM.INV", 3, 3, Adapt(BinomInv), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("CHISQ.TEST", 2, 2, Adapt(ChiSquareTest), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All); // Returns the test for independence
            ce.RegisterFunction("CHITEST", 2, 2, Adapt(ChiSquareTest), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("CORREL", 2, 2, Adapt(Correl), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the correlation coefficient between two data sets
            ce.RegisterFunction("COUNT", 1, 255, Count, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("COUNTA", 1, 255, CountA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("COUNTBLANK", 1, 1, Adapt(CountBlank), FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("COUNTIF", 2, 2, Adapt((Func<CalcContext, AnyValue, ScalarValue, AnyValue>)CountIf), FunctionFlags.Range, AllowRange.Only, 0);
            ce.RegisterFunction("COUNTIFS", 2, 255, AdaptIfs(CountIfs), FunctionFlags.Range, AllowRange.Only, Enumerable.Range(0, 128).Select(x => x * 2).ToArray());
            ce.RegisterFunction("COVAR", 2, 2, Adapt(Covar), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns covariance, the average of the products of paired deviations
            ce.RegisterFunction("COVARIANCE.P", 2, 2, Adapt(Covar), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("COVARIANCE.S", 2, 2, Adapt(CovarianceS), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All); // Returns the sample covariance
            ce.RegisterFunction("CRITBINOM", 3, 3, Adapt(BinomInv), FunctionFlags.Scalar); // Returns the smallest value for which the cumulative binomial distribution is not less than a criterion value
            ce.RegisterFunction("DEVSQ", 1, 255, DevSq, FunctionFlags.Range, AllowRange.All); // Returns the sum of squares of deviations
            ce.RegisterFunction("FISHER", 1, 1, Adapt(Fisher), FunctionFlags.Scalar); // Returns the Fisher transformation
            ce.RegisterFunction("FISHERINV", 1, 1, Adapt(FisherInv), FunctionFlags.Scalar); // Returns the inverse of the Fisher transformation
            ce.RegisterFunction("FORECAST", 3, 3, Adapt(Forecast), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Except, 0); // Returns a value along a linear trend
            ce.RegisterFunction("FORECAST.LINEAR", 3, 3, Adapt(Forecast), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.Except, 0);
            ce.RegisterFunction("FREQUENCY", 2, 2, Frequency, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters, AllowRange.All); // Returns a frequency distribution as a vertical array
            ce.RegisterFunction("F.TEST", 2, 2, FTest, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All); // Returns the result of an F-test
            ce.RegisterFunction("FTEST", 2, 2, FTest, FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All);
            ce.RegisterFunction("GEOMEAN", 1, 255, GeoMean, FunctionFlags.Range, AllowRange.All); // Returns the geometric mean
            ce.RegisterFunction("HARMEAN", 1, 255, HarMean, FunctionFlags.Range, AllowRange.All); // Returns the harmonic mean
            ce.RegisterFunction("INTERCEPT", 2, 2, Adapt(Intercept), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the intercept of the linear regression line
            ce.RegisterFunction("KURT", 1, 255, Kurt, FunctionFlags.Range, AllowRange.All); // Returns the kurtosis of a data set
            ce.RegisterFunction("LARGE", 2, 2, Adapt(Large), FunctionFlags.Range, AllowRange.Only, 0);
            ce.RegisterFunction("MAX", 1, 255, Max, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MAXA", 1, 255, MaxA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MAXIFS", 3, 253, AdaptIfs(MaxIfs), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, new[] { 0 }.Concat(Enumerable.Range(0, 126).Select(x => x * 2 + 1)).ToArray()); // Returns the largest number of the cells that meet all criteria
            ce.RegisterFunction("MEDIAN", 1, 255, Median, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MIN", 1, 255, Min, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MINA", 1, 255, MinA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("MINIFS", 3, 253, AdaptIfs(MinIfs), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, new[] { 0 }.Concat(Enumerable.Range(0, 126).Select(x => x * 2 + 1)).ToArray()); // Returns the smallest number of the cells that meet all criteria
            ce.RegisterFunction("MODE", 1, 255, Mode, FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the most common value in a data set
            ce.RegisterFunction("MODE.MULT", 1, 255, ModeMult, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All); // Returns the most common values in a data set as a vertical array
            ce.RegisterFunction("MODE.SNGL", 1, 255, Mode, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.All);
            ce.RegisterFunction("NORMDIST", 4, 4, Adapt(NormDist), FunctionFlags.Scalar); // Returns the normal cumulative distribution
            ce.RegisterFunction("NORM.DIST", 4, 4, Adapt(NormDist), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("NORMINV", 3, 3, Adapt(NormInv), FunctionFlags.Scalar); // Returns the inverse of the normal cumulative distribution
            ce.RegisterFunction("NORM.INV", 3, 3, Adapt(NormInv), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("NORMSDIST", 1, 1, Adapt(NormSDist), FunctionFlags.Scalar); // Returns the standard normal cumulative distribution
            ce.RegisterFunction("NORM.S.DIST", 2, 2, Adapt(StandardNormalDist), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the standard normal distribution
            ce.RegisterFunction("NORMSINV", 1, 1, Adapt(NormSInv), FunctionFlags.Scalar); // Returns the inverse of the standard normal cumulative distribution
            ce.RegisterFunction("NORM.S.INV", 1, 1, Adapt(NormSInv), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("PEARSON", 2, 2, Adapt(Correl), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the Pearson product moment correlation coefficient
            ce.RegisterFunction("PERCENTILE", 2, 2, Adapt(Percentile), FunctionFlags.Range, AllowRange.Only, 0); // Returns the k-th percentile of values in a range
            ce.RegisterFunction("PERCENTILE.EXC", 2, 2, Adapt(PercentileExc), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0); // Returns the k-th percentile of values in a range, without the first and the last percentile
            ce.RegisterFunction("PERCENTILE.INC", 2, 2, Adapt(Percentile), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0);
            ce.RegisterFunction("PERCENTRANK", 2, 3, WithDefaults(AdaptPercentRank(PercentRank), 2, 3), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0); // Returns the percentage rank of a value in a data set
            ce.RegisterFunction("PERCENTRANK.EXC", 2, 3, WithDefaults(AdaptPercentRank(PercentRankExc), 2, 3), FunctionFlags.Range | FunctionFlags.Future | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0); // Returns the percentage rank of a value in a data set, without 0 and 1
            ce.RegisterFunction("PERCENTRANK.INC", 2, 3, WithDefaults(AdaptPercentRank(PercentRank), 2, 3), FunctionFlags.Range | FunctionFlags.Future | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0);
            ce.RegisterFunction("PERMUT", 2, 2, Adapt(Permut), FunctionFlags.Scalar); // Returns the number of permutations for a given number of objects
            ce.RegisterFunction("PERMUTATIONA", 2, 2, Adapt(PermutationA), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the number of permutations with repetitions for a given number of objects
            ce.RegisterFunction("POISSON", 3, 3, Adapt(Poisson), FunctionFlags.Scalar); // Returns the Poisson distribution
            ce.RegisterFunction("POISSON.DIST", 3, 3, Adapt(Poisson), FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterFunction("PROB", 3, 4, WithErrorOrder(Prob, 0, 1), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Only, 0, 1); // Returns the probability that values in a range are between two limits
            ce.RegisterFunction("QUARTILE", 2, 2, Adapt(Quartile), FunctionFlags.Range, AllowRange.Only, 0); // Returns the quartile of a data set
            ce.RegisterFunction("QUARTILE.EXC", 2, 2, Adapt(QuartileExc), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0); // Returns the quartile of a data set, without the minimum and the maximum
            ce.RegisterFunction("QUARTILE.INC", 2, 2, Adapt(Quartile), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0);
            ce.RegisterFunction("RANK", 2, 3, AdaptRank(Rank), FunctionFlags.Range, AllowRange.Only, 1); // Returns the rank of a number in a list of numbers
            ce.RegisterFunction("RANK.AVG", 2, 3, AdaptRank(RankAvg), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 1); // Returns the rank of a number in a list of numbers. Equal numbers have the average rank
            ce.RegisterFunction("RANK.EQ", 2, 3, AdaptRank(Rank), FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 1);
            ce.RegisterFunction("RSQ", 2, 2, Adapt(Rsq), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the square of the Pearson product moment correlation coefficient
            ce.RegisterFunction("SKEW", 1, 255, Skew, FunctionFlags.Range, AllowRange.All); // Returns the skewness of a distribution
            ce.RegisterFunction("SKEW.P", 1, 255, SkewP, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // Returns the skewness of a distribution, where the data set is the full population
            ce.RegisterFunction("SLOPE", 2, 2, Adapt(Slope), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the slope of the linear regression line
            ce.RegisterFunction("SMALL", 2, 2, Adapt(Small), FunctionFlags.Range, AllowRange.Only, 0); // Returns the k-th smallest value in a data set
            ce.RegisterFunction("STANDARDIZE", 3, 3, Adapt(Standardize), FunctionFlags.Scalar); // Returns a normalized value
            ce.RegisterFunction("STDEV", 1, 255, StDev, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEVA", 1, 255, StDevA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEVP", 1, 255, StDevP, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEVPA", 1, 255, StDevPA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEV.S", 1, 255, StDev, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STDEV.P", 1, 255, StDevP, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("STEYX", 2, 2, Adapt(StEyx), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the standard error of the predicted y-value for each x in the regression
            ce.RegisterFunction("TRIMMEAN", 2, 2, TrimMean, FunctionFlags.Range, AllowRange.Only, 0); // Returns the mean of the interior of a data set
            ce.RegisterFunction("T.TEST", 4, 4, TTest, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.Only, 0, 1); // Returns the probability associated with a Student's t-test
            ce.RegisterFunction("TTEST", 4, 4, TTest, FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.Only, 0, 1);
            ce.RegisterFunction("VAR", 1, 255, Var, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VARA", 1, 255, VarA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VARP", 1, 255, VarP, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VARPA", 1, 255, VarPA, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VAR.S", 1, 255, Var, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("VAR.P", 1, 255, VarP, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("Z.TEST", 2, 3, ZTest, FunctionFlags.Range | FunctionFlags.Future, AllowRange.Only, 0); // Returns the one-tailed probability-value of a z-test
            ce.RegisterFunction("ZTEST", 2, 3, ZTest, FunctionFlags.Range, AllowRange.Only, 0);

            ce.RefuseSheetRanges(XLError.CellReference, "F.TEST", "FTEST", "MODE", "MODE.MULT", "MODE.SNGL");
            ce.RefuseExternalReferences("AVERAGEIF", "AVERAGEIFS", "COUNTIF", "COUNTIFS", "MAXIFS", "MINIFS");
        }

        private static AnyValue AveDev(CalcContext ctx, Span<AnyValue> args)
        {
            if (!GetNumbers(ctx, args).TryPickT0(out var numbers, out var error))
                return error;

            if (numbers.Count == 0)
                return XLError.NumberInvalid;

            var mean = GetCorrectedMean(numbers);
            var deviations = 0d;
            foreach (var number in numbers)
                deviations = RegisterMath.Add(deviations, Math.Abs(RegisterMath.Subtract(number, mean)));

            return Divide(deviations, numbers.Count);
        }

        private static AnyValue Average(CalcContext ctx, Span<AnyValue> args)
        {
            return Average(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Average(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!tally.Tally(ctx, args, new RunningSum()).TryPickT0(out var sum, out var error))
                return error;

            return sum.Count == 0 ? XLError.DivisionByZero : XLMath.ToZeroIfSubnormal(RegisterMath.Divide(sum.Corrected, sum.Count));
        }

        /// <summary>
        /// Get the average without the correction of a last sum that is almost zero.
        /// </summary>
        internal static AnyValue AverageWithoutCorrection(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!tally.Tally(ctx, args, new RunningSum()).TryPickT0(out var sum, out var error))
                return error;

            return sum.Count == 0 ? XLError.DivisionByZero : XLMath.ToZeroIfSubnormal(RegisterMath.Divide(sum.Total, sum.Count));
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
            if (!range.TryPickSearchedArea(out var area, out var areaError))
                return areaError;

            if (!averageRange.TryPickSearchedArea(out _, out var averageAreaError))
                return averageAreaError;

            var tally = new TallyCriteria();
            if (Criteria.IsTooLong(selectionCriteria))
                return XLError.IncompatibleValue;

            tally.Add(area, Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem));
            return AverageWithoutCorrection(ctx, new[] { averageRange }, tally);
        }

        private static AnyValue AverageIfs(CalcContext ctx, AnyValue averageRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            return CreateTally(ctx, averageRange, criteriaRanges).TryPickT0(out var tally, out var error)
                ? AverageWithoutCorrection(ctx, new[] { averageRange }, tally)
                : error;
        }

        /// <summary>
        /// Create a tally of a range with one or more criteria, e.g. for <c>AVERAGEIFS</c>.
        /// </summary>
        private static OneOf<TallyCriteria, XLError> CreateTally(CalcContext ctx, AnyValue tallyRange, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            if (!tallyRange.TryPickSearchedArea(out var tallyArea, out var tallyAreaError))
                return tallyAreaError;

            var tally = new TallyCriteria();
            foreach (var (selectionRange, selectionCriteria) in criteriaRanges)
            {
                if (!selectionRange.TryPickSearchedArea(out var selectionArea, out var selectionAreaError))
                    return selectionAreaError;

                // All areas must have same size, that is different
                // from AVERAGEIF where areas can have different size.
                if (tallyArea.RowSpan != selectionArea.RowSpan ||
                    tallyArea.ColumnSpan != selectionArea.ColumnSpan)
                    return XLError.IncompatibleValue;

                if (Criteria.IsTooLong(selectionCriteria))
                    return XLError.IncompatibleValue;

                tally.Add(selectionArea, Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem));
            }

            return tally;
        }

        private static AnyValue BinomDist(CalcContext ctx, double numberSuccesses, double numberTrials, double successProbability, bool cumulativeFlag)
        {
            ctx.ThrowIfCancelled();
            var x = Math.Truncate(numberSuccesses);
            var n = Math.Truncate(numberTrials);
            var p = successProbability;
            if (numberSuccesses < 0 || numberTrials is < 0 or >= int.MaxValue || x > n || p is < 0 or > 1)
                return XLError.NumberInvalid;

            if (p == 0)
                return cumulativeFlag || x == 0 ? 1 : 0;

            if (p == 1)
            {
                // Excel has no probability for zero successes, except in the sum.
                if (x == 0 && n > 0 && !cumulativeFlag)
                    return XLError.NumberInvalid;

                return x == n ? 1 : 0;
            }

            var q = RegisterMath.Subtract(1, p);
            var result = cumulativeFlag ? GetBinomialTail(x, n, p, q) : ProbabilityMass.GetBinomial(x, n, p, q);
            return GetBinomialResult(result, x, n).ToAnyValue();
        }

        private static ScalarValue BinomDistRange(CalcContext ctx, double numberTrials, double successProbability, double minSuccesses, double? maxSuccesses)
        {
            var n = Math.Truncate(numberTrials);
            var first = Math.Truncate(minSuccesses);
            var last = Math.Truncate(maxSuccesses ?? minSuccesses);
            var p = successProbability;
            if (p is < 0 or > 1 || numberTrials is < 0 or >= int.MaxValue || minSuccesses < 0 || maxSuccesses < 0 || last < first || last > n)
                return XLError.NumberInvalid;

            if (p is 0 or 1)
            {
                var onlyResult = p == 0 ? 0 : n;
                return first <= onlyResult && onlyResult <= last ? 1 : 0;
            }

            var q = RegisterMath.Subtract(1, p);
            if (first == last)
                return GetBinomialResult(ProbabilityMass.GetBinomial(first, n, p, q), first, n);

            // No other success is possible if the complement of the probability is 1.
            if (first > 0 && q == 1)
                return 0;

            var below = first == 0 ? 0 : GetBinomialTail(first - 1, n, p, q);
            if (first == 1 && double.IsSubnormal(below))
                return XLError.DivisionByZero;

            // The difference of the upper tails has more digits if the lower tails are near 1.
            const double maxLowerTail = 0.9;
            var (larger, smaller) = below > maxLowerTail
                ? (GetUpperTail(first - 1), GetUpperTail(last))
                : (XLMath.ToZeroIfSubnormal(GetBinomialTail(last, n, p, q)), XLMath.ToZeroIfSubnormal(below));
            if (double.IsSubnormal(smaller))
                return XLError.DivisionByZero;

            // A small difference of large tails has lost its digits, so add the probabilities.
            const double minRatio = 0.001;
            var difference = RegisterMath.Subtract(larger, smaller);
            if (!(difference < RegisterMath.Multiply(minRatio, smaller)))
                return GetResultOfDistribution(difference);

            var sum = 0d;
            var mode = RegisterMath.Multiply(n + 1, p);
            for (var x = first; x <= last; ++x)
            {
                ctx.ThrowIfCancelled();
                var mass = ProbabilityMass.GetBinomial(x, n, p, q);
                if (mass == 0 && x > mode)
                    break;

                sum = RegisterMath.Add(sum, mass);
            }

            return GetResultOfDistribution(sum);

            // The probability of more than x successes. The last one is a power, which Excel does not accept without all digits.
            double GetUpperTail(double x)
            {
                if (x == n)
                    return 0;

                if (x == 0)
                    return -RegisterMath.ExpMinusOne(RegisterMath.Multiply(n, ElementaryMath.Log(q)));

                return x == n - 1
                    ? IncompleteBeta.GetTails(1, n, q, RegisterMath.Subtract(1, q)).Upper
                    : XLMath.ToZeroIfSubnormal(IncompleteBeta.GetTails(x + 1, n - x, p, q).Lower);
            }
        }

        private static ScalarValue BinomInv(CalcContext ctx, double numberTrials, double successProbability, double alpha)
        {
            var n = Math.Truncate(numberTrials);
            var p = successProbability;
            if (numberTrials is < 0 or >= int.MaxValue || p is <= 0 or >= 1 || alpha is <= 0 or >= 1)
                return XLError.NumberInvalid;

            if (XLMath.IsZeroAsLogical(p) || XLMath.IsZeroAsLogical(alpha))
                return XLError.NumberInvalid;

            // Use the tails of BINOM.DIST, so the result of BINOM.DIST as the criterion gives its number of successes. Excel
            // has the exception that the tail of zero successes gives one success.
            var q = RegisterMath.Subtract(1, p);
            if (alpha < GetBinomialTail(0, n, p, q))
                return 0;

            var (low, high) = (0L, (long)n);
            while (high - low > 1)
            {
                var middle = (low + high) / 2;
                if (GetBinomialTail(middle, n, p, q) >= alpha)
                    high = middle;
                else
                    low = middle;
            }

            return high;
        }

        /// <summary>
        /// The probability of not more than <paramref name="x"/> successes in <paramref name="n"/> trials.
        /// </summary>
        private static double GetBinomialTail(double x, double n, double p, double q)
        {
            if (x == n)
                return 1;

            return x == 0 ? ProbabilityMass.GetBinomial(0, n, p, q) : IncompleteBeta.GetTails(x + 1, n - x, p, q).Upper;
        }

        /// <summary>
        /// Get the result of a binomial distribution. The first and the last probability are powers, and Excel does not change
        /// a power that is less than the smallest normal number.
        /// </summary>
        private static ScalarValue GetBinomialResult(double value, double x, double n)
        {
            return double.IsSubnormal(value) && (x == 0 || x == n) ? value : GetResultOfDistribution(value);
        }

        /// <summary>
        /// Get the result of a distribution. Excel uses zero for a number that is less than the smallest normal number.
        /// </summary>
        private static ScalarValue GetResultOfDistribution(double value)
        {
            return double.IsFinite(value) ? XLMath.ToZeroIfSubnormal(value) : XLError.NumberInvalid;
        }

        private static AnyValue ChiSquareTest(CalcContext ctx, Array[] arrays)
        {
            var actual = arrays[0];
            if (GetErrorOfSingleValue(arrays[0]) is { } error1)
                return error1;

            if (GetErrorOfSingleValue(arrays[1]) is { } error2)
                return error2;

            if (!GetPairs(ctx, actual, arrays[1]).TryPickT0(out var pairs, out var error))
                return error;

            if (actual.Width == 1 && actual.Height == 1)
                return XLError.NoValueAvailable;

            if (pairs.Count == 0 && !(HasNumber(actual) && HasNumber(arrays[1])))
                return XLError.DivisionByZero;

            var sum = 0d;
            foreach (var (observed, expected) in pairs)
            {
                if (XLMath.IsZeroAsLogical(expected))
                    return XLError.DivisionByZero;

                // Excel has no result for a divisor without all digits.
                if (double.IsSubnormal(expected))
                    return XLError.NumberInvalid;

                var difference = RegisterMath.Subtract(observed, expected);
                var square = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(difference, difference));
                sum = RegisterMath.Add(sum, RegisterMath.Divide(square, expected));

                // A square, a quotient or a sum can be out of the range of a double.
                if (!double.IsFinite(sum))
                    return XLError.NumberInvalid;
            }

            // A negative expected value can make the sum negative.
            if (sum < 0)
                return XLError.NumberInvalid;

            var degreesOfFreedom = actual.Width > 1 && actual.Height > 1
                ? (actual.Width - 1d) * (actual.Height - 1d)
                : Math.Max(actual.Width, actual.Height) - 1d;
            return Distributions.GetUpperTailOfChiSquare(sum, degreesOfFreedom).ToAnyValue();
        }

        private static AnyValue Correl(CalcContext ctx, Array[] arrays)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count == 0)
                return XLError.DivisionByZero;

            return sample.GetCorrelation(sample.Count).ToAnyValue();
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
            if (!arg.TryPickSearchedArea(out var area, out var error))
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
            if (!countRange.TryPickSearchedArea(out var countArea, out var areaError))
                return areaError;

            var tally = new TallyCriteria(static _ => 1);
            if (Criteria.IsTooLong(selectionCriteria))
                return XLError.IncompatibleValue;

            var criteria = Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem);
            tally.Add(countArea, criteria);

            // TallyCriteria only sums up the value.
            var result = tally.Tally(ctx, new[] { countRange }, new CountState(0));
            if (!result.TryPickT0(out var state, out var error))
                return error;

            return state.Count;
        }

        private static AnyValue CountIfs(CalcContext ctx, List<(AnyValue Range, ScalarValue Criteria)> criteriaRanges)
        {
            if (!criteriaRanges[0].Range.TryPickSearchedArea(out var countArea, out var areaError))
                return areaError;

            var tally = new TallyCriteria(static _ => 1);
            foreach (var (selectionRange, selectionCriteria) in criteriaRanges)
            {
                if (Criteria.IsTooLong(selectionCriteria))
                    return XLError.IncompatibleValue;

                var criteria = Criteria.Create(selectionCriteria, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem);
                if (!selectionRange.TryPickSearchedArea(out var selectionArea, out var selectionAreaError))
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

            return Divide(sample.ProductDiff, sample.Count);
        }

        private static AnyValue CovarianceS(CalcContext ctx, Array[] arrays)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count < 2)
                return XLError.DivisionByZero;

            return Divide(sample.ProductDiff, sample.Count - 1);
        }

        private static AnyValue DevSq(CalcContext ctx, Span<AnyValue> args)
        {
            if (!GetNumbers(ctx, args).TryPickT0(out var numbers, out var error))
                return error;

            // An outlier, most others return #DIV/0! when they can't calculate mean.
            if (numbers.Count == 0)
                return XLError.NumberInvalid;

            return GetSquareDiff(numbers, GetCorrectedMean(numbers));
        }

        private static ScalarValue Fisher(CalcContext ctx, double x)
        {
            if (x is <= -1 or >= 1)
                return XLError.NumberInvalid;

            // Excel stores the sum and the difference before the division, so a very small number gives 0.
            return 0.5 * ElementaryMath.Log(RegisterMath.Divide(RegisterMath.Add(1, x), RegisterMath.Subtract(1, x)));
        }

        private static ScalarValue FisherInv(CalcContext ctx, double y)
        {
            return Math.Tanh(y);
        }

        private static AnyValue Forecast(CalcContext ctx, double x, AnyValue knownY, AnyValue knownX)
        {
            if (!GetRegression(ctx, ToArray(ctx, knownY), ToArray(ctx, knownX)).TryPickT0(out var line, out var error))
                return error;

            return RegisterMath.Add(line.Intercept, Multiply(line.Slope, x));
        }

        private static AnyValue Frequency(CalcContext ctx, Span<AnyValue> args)
        {
            // Excel checks the bins before it reads the items of the data.
            if (!args[0].IsError && args[1].TryPickArray(out var binArray) && binArray.ContainsReference(ctx))
                return XLError.IncompatibleValue;

            if (!GetNumbers(ctx, args[..1]).TryPickT0(out var data, out var error))
                return error;

            // An array or a reference can have errors, and they are not bins.
            var binValues = args[1].TryPickScalar(out _, out _) ? TallyNumbers.Default : TallyNumbers.IgnoreErrors;
            if (!GetNumbers(ctx, args[1..], binValues).TryPickT0(out var bins, out error))
                return error;

            // Excel counts all numbers above one empty bin, if there are no bins.
            if (bins.Count == 0)
                return new NumberArray(new double[,] { { 0 }, { data.Count } });

            // The counts have the order of the bins in the argument, but each bin starts at the end of the next smaller bin.
            // The first of equal bins has the smallest index, so it is the first one after the sort.
            var limits = ctx.AllocateArray<(double Limit, int Index)>(bins.Count);
            for (var i = 0; i < limits.Length; ++i)
                limits[i] = (bins[i], i);

            System.Array.Sort(limits);
            var counts = ctx.AllocateArray<double>(bins.Count + 1, 1);
            foreach (var number in data)
            {
                ctx.ThrowIfCancelled();

                // Find the first bin that is not less than the number.
                var (first, last) = (0, limits.Length);
                while (first < last)
                {
                    var middle = (first + last) / 2;
                    if (limits[middle].Limit < number)
                        first = middle + 1;
                    else
                        last = middle;
                }

                // The last count is for the numbers above all bins.
                counts[first < limits.Length ? limits[first].Index : limits.Length, 0]++;
            }

            return new NumberArray(counts);
        }

        private static AnyValue FTest(CalcContext ctx, Span<AnyValue> args)
        {
            if (ReadSamples(ctx, args) is { } sampleError)
                return sampleError;

            if (!Moments.Create(ctx, args[..1]).TryPickT0(out var sample1, out var error))
                return GetErrorOfSample(error);

            if (!Moments.Create(ctx, args[1..]).TryPickT0(out var sample2, out error))
                return GetErrorOfSample(error);

            if (sample1.Count < 2 || sample2.Count < 2)
                return XLError.DivisionByZero;

            if (sample1.HasOverflow || sample2.HasOverflow)
                return XLError.NumberInvalid;

            if (sample1.Variance == 0 || sample2.Variance == 0)
                return XLError.DivisionByZero;

            // The larger variance is the numerator.
            if (sample1.Variance <= sample2.Variance)
                (sample1, sample2) = (sample2, sample1);

            double degrees1 = sample1.Count - 1;
            double degrees2 = sample2.Count - 1;
            var numerator = RegisterMath.Multiply(degrees1, RegisterMath.Divide(sample1.Variance, sample2.Variance));
            var divisor = RegisterMath.Add(degrees2, numerator);
            if (double.IsInfinity(divisor))
                return XLError.NumberInvalid;

            var x = XLMath.ToZeroIfSubnormal(RegisterMath.Divide(degrees2, divisor));
            var tail = IncompleteBeta.GetTails(degrees2 / 2, degrees1 / 2, x, RegisterMath.Divide(numerator, divisor)).Lower;
            return Distributions.ToResult(2 * Math.Min(tail, 1 - tail)).ToAnyValue();
        }

        private static AnyValue GeoMean(CalcContext ctx, Span<AnyValue> args)
        {
            if (!GetNumbers(ctx, args).TryPickT0(out var numbers, out var error))
                return error;

            if (numbers.Count == 0 || numbers.Exists(static number => !IsPositive(number)))
                return XLError.NumberInvalid;

            var first = numbers[0];
            if (numbers.TrueForAll(number => number == first))
                return first;

            // Excel multiplies the numbers without their exponents of 2, so the product is small.
            var product = 1d;
            var exponents = 0L;
            foreach (var number in numbers)
            {
                // Excel reads a number below the normal numbers as if it has a leading bit of 1.
                var isSubnormal = double.IsSubnormal(number);
                var exponent = isSubnormal ? -1023 : Math.ILogB(number);
                product = RegisterMath.Multiply(product, isSubnormal ? 1 + Math.ScaleB(number, 1022) : Math.ScaleB(number, -exponent));
                exponents += exponent;
            }

            if (!double.IsFinite(product))
                return XLError.NumberInvalid;

            // The root of 2^exponents is a whole power of 2 and the root of a rest.
            var (scale, rest) = Math.DivRem(exponents + Math.ILogB(product), numbers.Count);
            product = Math.ScaleB(product, -Math.ILogB(product));
            double logarithm;
            if (rest > 1023)
            {
                logarithm = RegisterMath.Add(ElementaryMath.Log(product), rest * ElementaryMath.Log(2));
            }
            else
            {
                product = AddToExponent(product, rest);
                if (!double.IsFinite(product))
                    return AddToExponent(1, scale);

                logarithm = ElementaryMath.Log(product);
            }

            var mean = RegisterMath.Multiply(logarithm, RegisterMath.Divide(1, numbers.Count));
            return AddToExponent(RegisterMath.Exp(mean), scale);
        }

        /// <summary>
        /// Multiply a number by a power of 2 as Excel does in <c>GEOMEAN</c>. Excel changes the 11 bits of the exponent. If the
        /// exponent is too small, the result is a different number or infinite.
        /// </summary>
        private static double AddToExponent(double number, long exponent)
        {
            const int significandBits = 52;
            const long maxExponentBits = 0x7FF;
            var bits = BitConverter.DoubleToInt64Bits(number);
            var exponentBits = ((bits >> significandBits) & maxExponentBits) + exponent;
            if (exponentBits >= maxExponentBits)
                return double.PositiveInfinity;

            var significand = bits & ((1L << significandBits) - 1);
            return BitConverter.Int64BitsToDouble(((exponentBits & maxExponentBits) << significandBits) | significand);
        }

        private static AnyValue HarMean(CalcContext ctx, Span<AnyValue> args)
        {
            if (!GetNumbers(ctx, args).TryPickT0(out var numbers, out var error))
                return error;

            if (numbers.Count == 0)
                return XLError.NoValueAvailable;

            // Excel reads all numbers and returns the last error.
            XLError? lastError = null;
            var sum = 0d;
            foreach (var number in numbers)
            {
                if (!IsPositive(number))
                {
                    lastError = XLError.NumberInvalid;
                }
                else if (double.IsSubnormal(number))
                {
                    lastError = XLError.DivisionByZero;
                }
                else
                {
                    sum = RegisterMath.Add(sum, Divide(1, number));
                    if (!double.IsFinite(sum))
                    {
                        lastError = XLError.NumberInvalid;
                        sum = 0;
                    }
                }
            }

            if (lastError is { } numberError)
                return numberError;

            var average = Divide(sum, numbers.Count);
            return average == 0 ? XLError.DivisionByZero : RegisterMath.Divide(1, average);
        }

        private static AnyValue Intercept(CalcContext ctx, Array[] arrays)
        {
            if (!GetRegression(ctx, arrays[0], arrays[1]).TryPickT0(out var line, out var error))
                return error;

            return line.Intercept;
        }

        private static AnyValue Kurt(CalcContext ctx, Span<AnyValue> args)
        {
            if (!Moments.Create(ctx, args).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count < 4)
                return XLError.DivisionByZero;

            var n = (double)sample.Count;
            if (!sample.GetStandardDeviation(n - 1).TryPickT0(out var deviation, out error))
                return error;

            var fourthPowers = 0d;
            foreach (var number in sample.Values)
            {
                var normalized = RegisterMath.Divide(RegisterMath.Subtract(number, sample.Mean), deviation);
                var square = RegisterMath.Multiply(normalized, normalized);
                fourthPowers = RegisterMath.Add(fourthPowers, RegisterMath.Multiply(square, square));
            }

            var divisor = RegisterMath.Multiply(n - 2, n - 3);
            var factor = RegisterMath.Divide(RegisterMath.Multiply(n, n + 1), RegisterMath.Multiply(RegisterMath.Multiply(n - 1, n - 2), n - 3));
            var offset = RegisterMath.Divide(RegisterMath.Multiply(3, RegisterMath.Multiply(n - 1, n - 1)), divisor);
            return RegisterMath.Subtract(RegisterMath.Multiply(factor, fourthPowers), offset);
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
            return GetNumbers(ctx, args).TryPickT0(out var numbers, out var error) ? Median(numbers) : error;
        }

        private static AnyValue Median(List<double> allNumbers)
        {
            if (allNumbers.Count == 0)
                return XLError.NumberInvalid;

            allNumbers.Sort();

            var halfIndex = allNumbers.Count / 2;
            var hasEvenCount = allNumbers.Count % 2 == 0;
            if (hasEvenCount)
            {
                // Excel adds half of the difference. The half of the sum can have a different last digit.
                var (lower, upper) = (allNumbers[halfIndex - 1], allNumbers[halfIndex]);
                var half = XLMath.ToZeroIfSubnormal(RegisterMath.Subtract(upper, lower) / 2);
                return double.IsFinite(half) ? RegisterMath.Add(lower, half) : (lower + upper) / 2;
            }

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
            if (!GetModes(ctx, args).TryPickT0(out var modes, out var error))
                return error;

            return modes[0];
        }

        private static AnyValue ModeMult(CalcContext ctx, Span<AnyValue> args)
        {
            if (!GetModes(ctx, args).TryPickT0(out var modes, out var error))
                return error;

            var result = ctx.AllocateArray<double>(modes.Count, 1);
            for (var i = 0; i < modes.Count; ++i)
                result[i, 0] = modes[i];

            return new NumberArray(result);
        }

        /// <summary>
        /// Get the numbers with the most occurrences, in the order of their first occurrence.
        /// </summary>
        private static OneOf<List<double>, XLError> GetModes(CalcContext ctx, Span<AnyValue> args)
        {
            // The errors of single values and single cells come before the errors in arrays and larger areas.
            foreach (var arg in args)
            {
                if (GetModeArgumentError(ctx, arg) is { } argumentError)
                    return argumentError;
            }

            var numbers = new List<double>();
            foreach (var arg in args)
            {
                IEnumerable<ScalarValue> values = !arg.TryPickScalar(out var scalar, out var collection)
                    ? collection.TryPickT0(out var array, out var reference) ? array : ctx.GetNonBlankValues(reference)
                    : [scalar];

                foreach (var value in values)
                {
                    ctx.ThrowIfCancelled();
                    if (value.TryPickError(out var error))
                        return error;

                    if (value.TryPickNumber(out var number))
                        numbers.Add(number);
                }
            }

            return GetModes(numbers);
        }

        /// <summary>
        /// A blank argument, a single blank cell, a union and a range of sheets are errors. All other values that are not
        /// numbers have no effect.
        /// </summary>
        private static XLError? GetModeArgumentError(CalcContext ctx, in AnyValue arg)
        {
            if (arg.TryPickScalar(out var scalar, out var collection))
                return scalar.TryPickError(out var error) ? error : scalar.IsBlank ? XLError.IncompatibleValue : null;

            if (collection.TryPickT0(out _, out var reference))
                return null;

            if (reference.Areas.Count > 1)
                return reference.AreasError;

            if (!reference.TryGetSingleCellValue(out var cellValue, ctx))
                return null;

            return cellValue.TryPickError(out var cellError) ? cellError : cellValue.IsBlank ? XLError.IncompatibleValue : null;
        }

        private static OneOf<List<double>, XLError> GetModes(List<double> numbers)
        {
            var counts = new Dictionary<double, int>();
            foreach (var number in numbers)
                counts[number] = counts.TryGetValue(number, out var count) ? count + 1 : 1;

            var modes = new List<double>();
            var maxCount = 1;
            foreach (var number in numbers)
            {
                // Each number is a mode only one time.
                if (!counts.Remove(number, out var count) || count == 1 || count < maxCount)
                    continue;

                if (count > maxCount)
                    modes.Clear();

                modes.Add(number);
                maxCount = count;
            }

            if (modes.Count == 0)
                return XLError.NoValueAvailable;

            return modes;
        }

        private static AnyValue NormDist(CalcContext ctx, double x, double mean, double standardDeviation, bool cumulative)
        {
            return GetNormalDist(x, mean, standardDeviation, cumulative).ToAnyValue();
        }

        internal static ScalarValue GetNormalDist(double x, double mean, double standardDeviation, bool cumulative)
        {
            if (standardDeviation <= 0 || XLMath.IsZeroAsLogical(standardDeviation))
                return XLError.NumberInvalid;

            // Excel uses zero for a divisor without all digits.
            if (double.IsSubnormal(standardDeviation))
                return XLError.DivisionByZero;

            var z = RegisterMath.Divide(RegisterMath.Subtract(x, mean), standardDeviation);
            if (cumulative)
                return double.IsFinite(z) ? NormalDistribution.Cumulative(z) : XLError.NumberInvalid;

            var square = RegisterMath.Multiply(z, z);
            if (double.IsInfinity(square))
                return XLError.NumberInvalid;

            var exponential = RegisterMath.Divide(RegisterMath.Exp(-square / 2), standardDeviation);
            return XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(exponential, NormalDistribution.DensityAtZero));
        }

        private static ScalarValue NormInv(CalcContext ctx, double probability, double mean, double standardDeviation)
        {
            // The result is a sum, and Excel does not change a sum that is less than the smallest normal number.
            var value = NormalDistribution.GetQuantile(probability, mean, standardDeviation);
            return double.IsFinite(value) ? value : XLError.NumberInvalid;
        }

        private static ScalarValue NormSDist(CalcContext ctx, double z)
        {
            return NormalDistribution.Cumulative(z);
        }

        private static ScalarValue StandardNormalDist(CalcContext ctx, double z, bool cumulative)
        {
            return cumulative ? NormalDistribution.Cumulative(z) : Distributions.GetNormalDensity(z);
        }

        private static ScalarValue NormSInv(CalcContext ctx, double probability)
        {
            return NormInv(ctx, probability, 0, 1);
        }

        private static AnyValue Percentile(CalcContext ctx, AnyValue arrayParam, double k)
        {
            if (k is < 0 or > 1)
                return XLError.NumberInvalid;

            if (!GetNumbers(ctx, [arrayParam]).TryPickT0(out var numbers, out var error))
                return error;

            numbers.Sort();
            return Percentile(numbers, k).ToAnyValue();
        }

        private static ScalarValue Percentile(List<double> sortedNumbers, double k)
        {
            if (k is < 0 or > 1 || sortedNumbers.Count == 0)
                return XLError.NumberInvalid;

            return Interpolate(sortedNumbers, k * (sortedNumbers.Count - 1));
        }

        private static AnyValue PercentileExc(CalcContext ctx, AnyValue arrayParam, double k)
        {
            if (!GetNumbers(ctx, [arrayParam]).TryPickT0(out var numbers, out var error))
                return error;

            numbers.Sort();
            return PercentileExc(numbers, k).ToAnyValue();
        }

        private static ScalarValue PercentileExc(List<double> sortedNumbers, double k)
        {
            if (k is <= 0 or >= 1)
                return XLError.NumberInvalid;

            // There is no number to interpolate before the first and after the last number.
            var position = XLMath.SnapToInteger(k * (sortedNumbers.Count + 1d)) - 1;
            if (sortedNumbers.Count == 0 || position < 0 || position > sortedNumbers.Count - 1)
                return XLError.NumberInvalid;

            return Interpolate(sortedNumbers, position);
        }

        /// <summary>
        /// Calculate the functions 12 to 19 of <c>AGGREGATE</c> from the numbers of its array.
        /// </summary>
        /// <param name="ctx">The context of the formula.</param>
        /// <param name="function">The number of the function.</param>
        /// <param name="numbers">The numbers. The method can sort them.</param>
        /// <param name="k">The last argument of the functions 14 to 19, or null.</param>
        internal static AnyValue Aggregate(CalcContext ctx, int function, List<double> numbers, Array? k)
        {
            if (function == 12)
                return Median(numbers);

            if (function == 13)
                return GetModes(numbers).TryPickT0(out var modes, out var error) ? modes[0] : error;

            numbers.Sort();
            return k!.Apply(item =>
            {
                ctx.ThrowIfCancelled();
                if (!item.ToNumber(ctx).TryPickT0(out var number, out var itemError))
                    return itemError;

                return function switch
                {
                    14 => number < 1 || Math.Ceiling(number) > numbers.Count ? XLError.NumberInvalid : numbers[numbers.Count - (int)Math.Ceiling(number)],
                    15 => number < 1 || number > numbers.Count ? XLError.NumberInvalid : numbers[(int)Math.Floor(number) - 1],
                    16 => Percentile(numbers, number),
                    17 => Percentile(numbers, Math.Truncate(number) / 4),
                    18 => PercentileExc(numbers, number),
                    _ => PercentileExc(numbers, Math.Truncate(number) / 4)
                };
            }, ctx);
        }

        /// <summary>
        /// Get the number at a position of sorted numbers. The position starts at 0 and it can be between two numbers.
        /// </summary>
        private static ScalarValue Interpolate(List<double> numbers, double position)
        {
            var index = (int)position;
            var number = numbers[index];

            // Don't interpolate at an exact position. The last number has no next number.
            var fraction = position - index;
            if (fraction == 0)
                return number;

            // The difference can be infinite, e.g. between -1E308 and 1E308. Excel then gives #NUM!.
            var result = number + fraction * (numbers[index + 1] - number);
            return double.IsFinite(result) ? result : XLError.NumberInvalid;
        }

        private static AnyValue PercentRank(CalcContext ctx, AnyValue arrayParam, double x, double significance)
        {
            return GetPercentRank(ctx, arrayParam, x, significance, false);
        }

        private static AnyValue PercentRankExc(CalcContext ctx, AnyValue arrayParam, double x, double significance)
        {
            return GetPercentRank(ctx, arrayParam, x, significance, true);
        }

        private static AnyValue GetPercentRank(CalcContext ctx, AnyValue arrayParam, double x, double significance, bool isExclusive)
        {
            significance = Math.Truncate(significance);
            if (significance < 1)
                return XLError.NumberInvalid;

            if (!GetNumbers(ctx, [arrayParam]).TryPickT0(out var numbers, out var error))
                return error;

            if (numbers.Count == 0)
            {
                var isBlankCell = arrayParam.TryPickReference(out var reference, out _) &&
                                  reference.TryGetSingleCellValue(out var cellValue, ctx) &&
                                  cellValue.IsBlank;
                return isBlankCell ? XLError.NoValueAvailable : XLError.NumberInvalid;
            }

            // The position of the number in the sorted numbers, and the nearest numbers.
            var position = 0d;
            var isFound = false;
            var (previous, next) = (double.NegativeInfinity, double.PositiveInfinity);
            foreach (var number in numbers)
            {
                ctx.ThrowIfCancelled();
                if (number < x)
                {
                    position++;
                    previous = Math.Max(previous, number);
                }
                else if (number > x)
                {
                    next = Math.Min(next, number);
                }
                else
                {
                    isFound = true;
                }
            }

            if (!isFound)
            {
                if (double.IsInfinity(previous) || double.IsInfinity(next))
                    return XLError.NoValueAvailable;

                // The difference of two halves can't be infinite.
                position += (x / 2 - previous / 2) / (next / 2 - previous / 2) - 1;
            }

            double rank;
            if (isExclusive)
                rank = (position + 1) / (numbers.Count + 1d);
            else
                rank = numbers.Count == 1 ? 1 : position / (numbers.Count - 1);

            // A double has no more digits to remove.
            if (significance > 15)
                return rank;

            var scale = Math.Pow(10, significance);
            return Math.Floor(XLMath.SnapToInteger(rank * scale)) / scale;
        }

        private static ScalarValue Permut(CalcContext ctx, double number, double numberChosen)
        {
            var n = Math.Truncate(number);
            var k = Math.Truncate(numberChosen);
            if (number < 0 || numberChosen < 0 || n >= int.MaxValue || n < k)
                return XLError.NumberInvalid;

            // Excel multiplies from the smallest factor to the largest one. The product is infinite before the end of a long loop.
            var result = 1d;
            for (var factor = n - k + 1; factor <= n && double.IsFinite(result); factor++)
                result = RegisterMath.Multiply(result, factor);

            return double.IsFinite(result) ? result : XLError.NumberInvalid;
        }

        private static ScalarValue PermutationA(CalcContext ctx, double number, double numberChosen)
        {
            var n = Math.Truncate(number);
            var k = Math.Truncate(numberChosen);
            // The documentation has an error for the number 0, but Excel returns 0.
            if (number < 0 || n >= int.MaxValue || k is < 0 or >= int.MaxValue)
                return XLError.NumberInvalid;

            var result = n == 10 ? XLMath.PowOfTen((int)k) : XLMath.PowBySquares(n, (uint)k);
            return double.IsFinite(result) ? result : XLError.NumberInvalid;
        }

        private static ScalarValue Poisson(CalcContext ctx, double x, double mean, bool cumulative)
        {
            if (x < 0)
                return XLError.NumberInvalid;

            // Excel does not check the mean for zero events. This probability is a power, so it can be a subnormal number.
            x = Math.Truncate(x);
            if (x == 0)
                return RegisterMath.Exp(-mean);

            if (mean < 0)
                return XLError.NumberInvalid;

            if (mean == 0)
                return cumulative ? 1 : 0;

            return GetResultOfDistribution(cumulative
                ? IncompleteGamma.GetTails(RegisterMath.Add(x, 1), mean).Upper
                : ProbabilityMass.GetPoisson(x, mean));
        }

        private static AnyValue Prob(CalcContext ctx, Span<AnyValue> args)
        {
            if (!ToNumber(args[2], ctx).TryPickT0(out var lowerLimit, out var error))
                return error;

            var upperLimit = lowerLimit;
            if (args.Length > 3 && !ToNumber(args[3], ctx).TryPickT0(out upperLimit, out error))
                return error;

            if (!GetPairs(ctx, ToArray(ctx, args[0]), ToArray(ctx, args[1])).TryPickT0(out var pairs, out error))
                return error;

            if (pairs.Count == 0)
                return XLError.DivisionByZero;

            var total = 0d;
            var result = 0d;
            foreach (var (x, probability) in pairs)
            {
                // Excel accepts a probability of zero, and also one that is negative or more than 1.
                total = RegisterMath.Add(total, probability);
                if (x >= lowerLimit && x <= upperLimit)
                    result = RegisterMath.Add(result, probability);
            }

            // The sum of decimal fractions has rounding errors. Excel compares it as the operator = does.
            return XLMath.CompareAt15Digits(total, 1) == 0 ? result : XLError.NumberInvalid;
        }

        private static AnyValue Quartile(CalcContext ctx, AnyValue arrayParam, double quart)
        {
            return Percentile(ctx, arrayParam, Math.Truncate(quart) / 4);
        }

        private static AnyValue QuartileExc(CalcContext ctx, AnyValue arrayParam, double quart)
        {
            return PercentileExc(ctx, arrayParam, Math.Truncate(quart) / 4);
        }

        private static AnyValue Rank(CalcContext ctx, double number, AnyValue numbers, bool ascending)
        {
            return GetRank(ctx, number, numbers, ascending, false);
        }

        private static AnyValue RankAvg(CalcContext ctx, double number, AnyValue numbers, bool ascending)
        {
            return GetRank(ctx, number, numbers, ascending, true);
        }

        private static AnyValue GetRank(CalcContext ctx, double number, AnyValue numbers, bool ascending, bool isAverage)
        {
            // Excel accepts only a reference in the syntax.
            if (!numbers.TryPickReference(out var reference, out var referenceError))
                return referenceError;

            var equalCount = 0;
            var rank = 1;
            foreach (var value in ctx.GetNonBlankValues(reference))
            {
                ctx.ThrowIfCancelled();
                if (value.TryPickError(out var error))
                    return error;

                if (!value.TryPickNumber(out var other))
                    continue;

                if (other == number)
                    equalCount++;
                else if (ascending ? other < number : other > number)
                    rank++;
            }

            if (equalCount == 0)
                return XLError.NoValueAvailable;

            return isAverage ? rank + (equalCount - 1) / 2d : rank;
        }

        private static AnyValue Rsq(CalcContext ctx, Array[] arrays)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count == 0)
                return XLError.DivisionByZero;

            // Excel uses the variances of a sample here, but the variances of a population in CORREL.
            if (!sample.GetCorrelation(sample.Count - 1).TryPickNumber(out var correlation, out error))
                return error;

            return Multiply(correlation, correlation);
        }

        private static AnyValue Skew(CalcContext ctx, Span<AnyValue> args)
        {
            if (!Moments.Create(ctx, args).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count < 3)
                return XLError.DivisionByZero;

            var n = (double)sample.Count;
            if (!sample.GetSumOfCubes(n - 1).TryPickT0(out var cubes, out error))
                return error;

            return Multiply(RegisterMath.Divide(n, RegisterMath.Multiply(n - 1, n - 2)), cubes);
        }

        private static AnyValue SkewP(CalcContext ctx, Span<AnyValue> args)
        {
            if (!Moments.Create(ctx, args).TryPickT0(out var sample, out var error))
                return error;

            if (sample.Count < 3)
                return XLError.DivisionByZero;

            if (!sample.GetSumOfCubes(sample.Count).TryPickT0(out var cubes, out error))
                return error;

            return Divide(cubes, sample.Count);
        }

        private static AnyValue Slope(CalcContext ctx, Array[] arrays)
        {
            if (!GetRegression(ctx, arrays[0], arrays[1]).TryPickT0(out var line, out var error))
                return error;

            return line.Slope;
        }

        private static ScalarValue Standardize(CalcContext ctx, double x, double mean, double standardDeviation)
        {
            if (!IsPositive(standardDeviation))
                return XLError.NumberInvalid;

            if (double.IsSubnormal(standardDeviation))
                return XLError.DivisionByZero;

            var difference = RegisterMath.Subtract(x, mean);
            return double.IsFinite(difference) ? Divide(difference, standardDeviation) : XLError.NumberInvalid;
        }

        private static AnyValue StDev(CalcContext ctx, Span<AnyValue> args)
        {
            return StDev(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue StDev(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            return GetVariance(ctx, args, tally, isSample: true).TryPickT0(out var variance, out var error) ? RegisterMath.Sqrt(variance) : error;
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
            return GetVariance(ctx, args, tally, isSample: false).TryPickT0(out var variance, out var error) ? RegisterMath.Sqrt(variance) : error;
        }

        private static AnyValue StDevPA(CalcContext ctx, Span<AnyValue> args)
        {
            return StDevP(ctx, args, TallyAll.Default);
        }

        private static AnyValue StEyx(CalcContext ctx, Array[] arrays)
        {
            if (!PairedSample.Create(ctx, arrays[0], arrays[1]).TryPickT0(out var sample, out var error))
                return error;

            if (!sample.IsFinite)
                return XLError.NumberInvalid;

            if (sample.Count < 3 || sample.SquareDiff2 == 0)
                return XLError.DivisionByZero;

            // The difference has rounding errors if the points are near the line. So it can be negative, and Excel has an error then.
            var explained = Divide(Multiply(sample.ProductDiff, sample.ProductDiff), sample.SquareDiff2);
            var variance = Divide(RegisterMath.Subtract(sample.SquareDiff1, explained), sample.Count - 2);
            return variance >= 0 ? RegisterMath.Sqrt(variance) : XLError.NumberInvalid;
        }

        private static AnyValue TrimMean(CalcContext ctx, Span<AnyValue> args)
        {
            // Excel checks a value in the formula first, but a cell or an array after the percentage.
            var isValue = args[0].TryPickScalar(out _, out _);
            if (isValue && !GetNumbers(ctx, args[..1]).TryPickT0(out _, out var valueError))
                return valueError;

            if (!ToNumber(args[1], ctx).TryPickT0(out var percent, out var error))
                return error;

            if (!GetNumbers(ctx, args[..1]).TryPickT0(out var numbers, out error))
                return error;

            // Excel does not accept 100%. Its documentation accepts it.
            if (percent is < 0 or >= 1)
                return XLError.NumberInvalid;

            // The number of values to remove from each end.
            var trimmed = (int)Math.Floor(RegisterMath.Multiply(percent, numbers.Count)) / 2;
            var count = numbers.Count - 2 * trimmed;
            if (count == 0)
                return XLError.NumberInvalid;

            var sorted = numbers.ToArray();
            System.Array.Sort(sorted);
            var lowest = sorted[trimmed];
            var highest = sorted[^(trimmed + 1)];

            // Excel adds the values in their order. Then it subtracts the removed values that are equal to the first or to the last
            // of the other values.
            var sum = 0d;
            foreach (var number in numbers)
            {
                if (number >= lowest && number <= highest)
                    sum = RegisterMath.Add(sum, number);
            }

            for (var i = trimmed - 1; i >= 0 && sorted[i] == lowest; i--)
                sum = RegisterMath.Subtract(sum, lowest);

            for (var i = sorted.Length - trimmed; i < sorted.Length && sorted[i] == highest; i++)
                sum = RegisterMath.Subtract(sum, highest);

            return Divide(sum, count);
        }

        private static AnyValue TTest(CalcContext ctx, Span<AnyValue> args)
        {
            // A paired test ignores the references and the arrays in the second sample. The other tests read them as #NUM!. A lambda is an error.
            if (args[1].TryPickArray(out var second) && second.HasReferences)
            {
                second = NestedArray.ReadLambdas(second, ctx);
                var isPaired = ToNumber(args[3], ctx).TryPickT0(out var typeNumber, out _) && Math.Truncate(typeNumber) == 1;
                args[1] = isPaired
                    ? ReferencesArray.Read(NestedArray.Replace(second, string.Empty, ctx), ReferenceItems.Text, ctx)
                    : ReferencesArray.Read(NestedArray.Replace(second, XLError.NumberInvalid, ctx), ReferenceItems.NumberError, ctx);
            }

            if (ReadSamples(ctx, args[..2]) is { } sampleError)
                return sampleError;

            if (!ToNumber(args[2], ctx).TryPickT0(out var tails, out var error))
                return error;

            if (!ToNumber(args[3], ctx).TryPickT0(out var type, out error))
                return error;

            tails = Math.Truncate(tails);
            type = Math.Truncate(type);
            if (tails is not (1 or 2) || type is not (1 or 2 or 3))
                return XLError.NumberInvalid;

            double difference;
            double squareError;
            double degreesOfFreedom;
            if (type == 1)
            {
                if (!PairedSample.Create(ctx, ToArray(ctx, args[0]), ToArray(ctx, args[1])).TryPickT0(out var sample, out error))
                    return error;

                if (sample.Count < 2)
                    return XLError.DivisionByZero;

                if (!sample.IsFinite)
                    return XLError.NumberInvalid;

                degreesOfFreedom = sample.Count - 1;
                var covariance = Divide(sample.ProductDiff, degreesOfFreedom);
                var variance1 = Divide(sample.SquareDiff1, degreesOfFreedom);
                var variance2 = Divide(sample.SquareDiff2, degreesOfFreedom);
                var partOfVariance = RegisterMath.Subtract(variance1, MultiplyOrZero(2, covariance));
                if (double.IsInfinity(partOfVariance))
                    return XLError.NumberInvalid;

                var variance = Math.Max(AddOrZero(XLMath.ToZeroIfSubnormal(partOfVariance), variance2), 0);
                difference = RegisterMath.Subtract(sample.Mean1, sample.Mean2);
                squareError = Divide(variance, sample.Count);
            }
            else
            {
                if (!Moments.Create(ctx, args[..1]).TryPickT0(out var sample1, out error))
                    return GetErrorOfSample(error);

                if (!Moments.Create(ctx, args[1..2]).TryPickT0(out var sample2, out error))
                    return GetErrorOfSample(error);

                if (sample1.Count == 0 || sample2.Count == 0)
                    return XLError.DivisionByZero;

                if (sample1.HasOverflow || sample2.HasOverflow)
                    return XLError.NumberInvalid;

                if (sample1.Count == 1 || sample2.Count == 1)
                    return XLError.DivisionByZero;

                difference = RegisterMath.Subtract(sample1.Mean, sample2.Mean);
                if (type == 2)
                {
                    degreesOfFreedom = sample1.Count + sample2.Count - 2;
                    var squareDiff = AddOrZero(MultiplyOrZero(sample1.Count - 1, sample1.Variance), MultiplyOrZero(sample2.Count - 1, sample2.Variance));
                    var variance = Divide(squareDiff, degreesOfFreedom);
                    squareError = MultiplyOrZero(variance, RegisterMath.Add(RegisterMath.Divide(1, sample1.Count), RegisterMath.Divide(1, sample2.Count)));
                }
                else
                {
                    // The approximation of Welch and Satterthwaite. The degrees of freedom can have a fraction.
                    var error1 = Divide(sample1.Variance, sample1.Count);
                    var error2 = Divide(sample2.Variance, sample2.Count);
                    squareError = AddOrZero(error1, error2);
                    var divisor = AddOrZero(
                        Divide(MultiplyOrZero(error1, error1), sample1.Count - 1),
                        Divide(MultiplyOrZero(error2, error2), sample2.Count - 1));
                    if (divisor == 0)
                        return XLError.DivisionByZero;

                    degreesOfFreedom = Divide(MultiplyOrZero(squareError, squareError), divisor);
                }
            }

            if (squareError == 0)
                return XLError.DivisionByZero;

            var statistic = RegisterMath.Divide(difference, RegisterMath.Sqrt(squareError));
            var square = RegisterMath.Multiply(statistic, statistic);
            if (!double.IsFinite(square))
                return XLError.NumberInvalid;

            var sum = RegisterMath.Add(degreesOfFreedom, square);
            if (sum == 0)
                return XLError.DivisionByZero;

            if (degreesOfFreedom == 0)
                return XLError.NumberInvalid;

            var x = Divide(degreesOfFreedom, sum);
            var tail = IncompleteBeta.GetTails(degreesOfFreedom / 2, 0.5, x, RegisterMath.Subtract(1, x)).Lower;
            return Distributions.ToResult(tail / 2 * tails).ToAnyValue();
        }

        private static AnyValue Var(CalcContext ctx, Span<AnyValue> args)
        {
            return Var(ctx, args, TallyNumbers.Default);
        }

        internal static AnyValue Var(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            return GetVariance(ctx, args, tally, isSample: true).TryPickT0(out var variance, out var error) ? variance : error;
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
            return GetVariance(ctx, args, tally, isSample: false).TryPickT0(out var variance, out var error) ? variance : error;
        }

        private static AnyValue VarPA(CalcContext ctx, Span<AnyValue> args)
        {
            return VarP(ctx, args, TallyAll.Default);
        }

        private static AnyValue ZTest(CalcContext ctx, Span<AnyValue> args)
        {
            // Excel checks a value in the formula first, but a cell or an array after the other arguments.
            var isValue = args[0].TryPickScalar(out _, out _);
            if (isValue && !GetNumbers(ctx, args[..1]).TryPickT0(out _, out var valueError))
                return valueError;

            if (!ToNumber(args[1], ctx).TryPickT0(out var x, out var error))
                return error;

            double? sigma = null;
            if (args.Length > 2)
            {
                if (!ToNumber(args[2], ctx).TryPickT0(out var number, out error))
                    return error;

                sigma = number;
            }

            if (!GetNumbers(ctx, args[..1]).TryPickT0(out var sample, out error))
                return error;

            if (sample.Count == 0)
                return XLError.NoValueAvailable;

            if (sample.Count == 1)
                return XLError.DivisionByZero;

            if (sigma is { } sigmaOfUser && !IsPositive(sigmaOfUser))
                return XLError.NumberInvalid;

            var mean = GetCorrectedMean(sample);
            if (sigma is null)
            {
                var variance = RegisterMath.Divide(GetSquareDiff(sample, mean), sample.Count - 1);
                if (variance == 0)
                    return XLError.DivisionByZero;

                sigma = RegisterMath.Sqrt(XLMath.ToZeroIfSubnormal(variance));
            }

            if (!double.IsFinite(mean) || !double.IsFinite(sigma.Value))
                return XLError.NumberInvalid;

            var difference = XLMath.ToZeroIfSubnormal(RegisterMath.Subtract(x, mean));
            var z = RegisterMath.Divide(RegisterMath.Multiply(difference, RegisterMath.Sqrt(sample.Count)), XLMath.ToZeroIfSubnormal(sigma.Value));

            // Excel has the probability of the mean for a number that is out of the range of a double.
            return double.IsFinite(z) ? NormalDistribution.Cumulative(z) : 0.5;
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

            // Excel rounds the position up only for the largest numbers.
            var k = (int)Math.Min(largest ? Math.Ceiling(kParam) : Math.Truncate(kParam), int.MaxValue);

            IEnumerable<ScalarValue> values;
            long size;
            if (arrayParam.TryPickScalar(out var scalar, out var collection))
            {
                if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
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

            if (kParam > count)
                return XLError.NumberInvalid;

            System.Array.Sort(total, 0, count);

            return largest ? total[count - k] : total[k - 1];
        }

        /// <summary>
        /// Get the variance of a sample or of a population.
        /// </summary>
        private static OneOf<double, XLError> GetVariance(CalcContext ctx, Span<AnyValue> args, ITally tally, bool isSample)
        {
            if (!GetNumbers(ctx, args, tally).TryPickT0(out var numbers, out var error))
                return error;

            var count = numbers.Count;
            if (count == 0)
                return XLError.DivisionByZero;

            // Excel first calculates the variance from the sum of the numbers and the sum of their squares.
            var (sum, squareSum) = (0d, 0d);
            foreach (var number in numbers)
            {
                sum = RegisterMath.Add(sum, number);
                squareSum = RegisterMath.Add(squareSum, XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(number, number)));
            }

            var squareOfSum = RegisterMath.Multiply(sum, sum);
            var correction = RegisterMath.Divide(squareOfSum, count);
            var numerator = isSample
                ? RegisterMath.Subtract(squareSum, correction)
                : RegisterMath.Subtract(RegisterMath.Multiply(count, squareSum), squareOfSum);
            if (!double.IsFinite(numerator))
                return XLError.NumberInvalid;

            if (isSample && count == 1)
                return XLError.DivisionByZero;

            var divisor = isSample ? count - 1d : count;
            var variance = RegisterMath.Divide(numerator, isSample ? divisor : divisor * count);
            var mean = RegisterMath.Divide(sum, count);

            // The difference has lost many digits, so Excel uses the squares of the deviations from the mean.
            const double maxRatio = 0.99;
            const double minVarianceRatio = 1000;
            if (RegisterMath.Divide(correction, squareSum) > maxRatio || RegisterMath.Multiply(variance, minVarianceRatio) <= Math.Abs(mean))
            {
                var squareDiff = 0d;
                foreach (var number in numbers)
                {
                    var difference = RegisterMath.Subtract(number, mean);
                    squareDiff = RegisterMath.Add(squareDiff, XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(difference, difference)));
                }

                variance = RegisterMath.Divide(squareDiff, divisor);
            }

            return XLMath.ToZeroIfSubnormal(variance);
        }

        /// <summary>
        /// Get the mean from the same sum as <c>AVERAGE</c>. The sum is zero if the last addition gives almost zero.
        /// </summary>
        private static double GetCorrectedMean(List<double> numbers)
        {
            var (previous, sum) = (0d, 0d);
            foreach (var number in numbers)
            {
                previous = sum;
                sum = RegisterMath.Add(sum, number);
            }

            return Divide(XLMath.ToZeroIfAlmostZero(sum, previous), numbers.Count);
        }

        /// <summary>
        /// Calculate <c>SUM((x_i - mean)^2)</c>.
        /// </summary>
        private static double GetSquareDiff(List<double> numbers, double mean)
        {
            var sum = 0d;
            foreach (var number in numbers)
            {
                var difference = RegisterMath.Subtract(number, mean);
                sum = RegisterMath.Add(sum, Multiply(difference, difference));
            }

            return sum;
        }

        /// <summary>
        /// Is a number positive for Excel? A very small number is zero.
        /// </summary>
        private static bool IsPositive(double number) => number > 0 && !XLMath.IsZeroAsLogical(number);

        /// <summary>
        /// A product or a quotient that is too small for a double is zero in Excel.
        /// </summary>
        private static double Multiply(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

        /// <inheritdoc cref="Multiply"/>
        private static double Divide(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));

        /// <summary>
        /// <c>T.TEST</c> uses zero also for a sum or a product that is too large for a double.
        /// </summary>
        private static double AddOrZero(double x, double y) => ToZeroIfInfinite(RegisterMath.Add(x, y));

        /// <inheritdoc cref="AddOrZero"/>
        private static double MultiplyOrZero(double x, double y) => ToZeroIfInfinite(Multiply(x, y));

        private static double ToZeroIfInfinite(double number) => double.IsFinite(number) ? number : 0;

        /// <summary>
        /// Get the numbers of the arguments. A scalar argument must be a number, but an array or a reference can have other
        /// values.
        /// </summary>
        private static OneOf<List<double>, XLError> GetNumbers(CalcContext ctx, Span<AnyValue> args)
        {
            return GetNumbers(ctx, args, TallyNumbers.Default);
        }

        internal static OneOf<List<double>, XLError> GetNumbers(CalcContext ctx, Span<AnyValue> args, ITally tally)
        {
            if (!tally.Tally(ctx, args, new ValuesState(new List<double>())).TryPickT0(out var state, out var error))
                return error;

            return state.Values;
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
                return XLError.DivisionByZero;

            // The slope is 0 for an infinite sum of squares, and that is not the result.
            if (!double.IsFinite(sample.SquareDiff2) || !double.IsFinite(sample.ProductDiff))
                return XLError.NumberInvalid;

            if (sample.SquareDiff2 == 0)
                return XLError.DivisionByZero;

            var slope = Divide(sample.ProductDiff, sample.SquareDiff2);
            return new RegressionLine(slope, RegisterMath.Subtract(sample.Mean1, Multiply(slope, sample.Mean2)));
        }

        private readonly record struct RegressionLine(double Slope, double Intercept);

        /// <summary>
        /// Read the samples of <c>F.TEST</c> and <c>T.TEST</c>. A single value is an array with one item, so Excel ignores a text or a
        /// logical value.
        /// </summary>
        /// <returns>The first error of a sample with a single value. See also <see cref="GetErrorOfSingleValue(ScalarValue)"/>.</returns>
        private static XLError? ReadSamples(CalcContext ctx, Span<AnyValue> samples)
        {
            foreach (ref var sample in samples)
            {
                if (!sample.TryPickSingleOrMultiValue(out var value, out _, ctx))
                    continue;

                if (GetErrorOfSingleValue(value) is { } error)
                    return error;

                sample = new ScalarArray(value, 1, 1);
            }

            return null;
        }

        /// <inheritdoc cref="GetErrorOfSingleValue(ScalarValue)"/>
        internal static XLError? GetErrorOfSingleValue(Array array)
        {
            return array.Width == 1 && array.Height == 1 ? GetErrorOfSingleValue(array[0, 0]) : null;
        }

        /// <summary>
        /// Get the error of a sample with a single value. Excel examines such samples before the other checks, and it does not accept
        /// a single blank cell.
        /// </summary>
        private static XLError? GetErrorOfSingleValue(ScalarValue value)
        {
            if (value.IsBlank)
                return XLError.IncompatibleValue;

            return value.TryPickError(out var error) ? error : null;
        }

        /// <summary>
        /// Get the error for an error in a sample with more than one value. Excel does not return the error <c>#NULL!</c> of an item.
        /// </summary>
        internal static XLError GetErrorOfSample(XLError error) => error == XLError.NullValue ? XLError.NumberInvalid : error;

        internal static bool HasNumber(Array array) => array.Any(static value => value.IsNumber);

        /// <summary>
        /// Get the pairs of numbers at the same position of two arrays. The arrays can have a different shape, but must have
        /// the same number of values. A pair with a non-number is skipped.
        /// </summary>
        private static OneOf<List<(double Number1, double Number2)>, XLError> GetPairs(CalcContext ctx, Array array1, Array array2)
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
                    return GetErrorOfSample(error1);

                if (value2.TryPickError(out var currentError2))
                    error2 ??= GetErrorOfSample(currentError2);

                if (value1.TryPickNumber(out var number1) && value2.TryPickNumber(out var number2))
                    pairs.Add((number1, number2));
            }

            if (error2 is not null)
                return error2.Value;

            return pairs;
        }

        /// <summary>
        /// The mean and the deviations of a list of numbers.
        /// </summary>
        /// <param name="Values">The numbers.</param>
        /// <param name="Mean">Mean of the numbers. It can differ from equal numbers in the last digit.</param>
        /// <param name="SquareDiff"><c>SUM((x_i - mean_x)^2)</c>.</param>
        /// <param name="HasOverflow">Was a sum, a difference or a square too large for a double? Excel uses zero for it.</param>
        private readonly record struct Moments(List<double> Values, double Mean, double SquareDiff, bool HasOverflow)
        {
            internal int Count => Values.Count;

            /// <summary>
            /// The variance of a sample.
            /// </summary>
            internal double Variance => Divide(SquareDiff, Count - 1);

            internal static OneOf<Moments, XLError> Create(CalcContext ctx, Span<AnyValue> args)
            {
                if (!GetNumbers(ctx, args).TryPickT0(out var numbers, out var error))
                    return error;

                if (numbers.Count == 0)
                    return new Moments(numbers, 0, 0, false);

                var hasOverflow = false;
                var sum = 0d;
                foreach (var number in numbers)
                    sum = GetFinite(RegisterMath.Add(sum, number));

                var mean = RegisterMath.Divide(sum, numbers.Count);
                var squareDiff = 0d;
                foreach (var number in numbers)
                {
                    var difference = GetFinite(RegisterMath.Subtract(number, mean));
                    var square = GetFinite(Multiply(difference, difference));
                    squareDiff = GetFinite(RegisterMath.Add(squareDiff, square));
                }

                return new Moments(numbers, mean, squareDiff, hasOverflow);

                double GetFinite(double value)
                {
                    if (double.IsFinite(value))
                        return value;

                    hasOverflow = true;
                    return 0;
                }
            }

            /// <summary>
            /// Get the root of the variance.
            /// </summary>
            /// <param name="divisor">The divisor of the variance.</param>
            internal OneOf<double, XLError> GetStandardDeviation(double divisor)
            {
                var variance = Divide(SquareDiff, divisor);
                if (variance == 0)
                    return XLError.DivisionByZero;

                return HasOverflow ? XLError.NumberInvalid : RegisterMath.Sqrt(variance);
            }

            /// <summary>
            /// Calculate <c>SUM(((x_i - mean_x) / deviation)^3)</c>.
            /// </summary>
            /// <param name="divisor">The divisor of the variance.</param>
            internal OneOf<double, XLError> GetSumOfCubes(double divisor)
            {
                if (!GetStandardDeviation(divisor).TryPickT0(out var deviation, out var error))
                    return error;

                var sum = 0d;
                foreach (var value in Values)
                {
                    var normalized = RegisterMath.Divide(RegisterMath.Subtract(value, Mean), deviation);
                    sum = RegisterMath.Add(sum, Multiply(Multiply(normalized, normalized), normalized));
                }

                return sum;
            }
        }

        /// <summary>
        /// The sums of two lists of numbers, where the numbers at the same position are a pair.
        /// </summary>
        /// <param name="Count">Number of pairs.</param>
        /// <param name="Mean1">Mean of the first list.</param>
        /// <param name="Mean2">Mean of the second list.</param>
        /// <param name="SquareDiff1"><c>SUM((x_i - mean_x)^2)</c> of the first list.</param>
        /// <param name="SquareDiff2"><c>SUM((x_i - mean_x)^2)</c> of the second list.</param>
        /// <param name="ProductDiff"><c>SUM((x_i - mean_x) * (y_i - mean_y))</c>.</param>
        private readonly record struct PairedSample(int Count, double Mean1, double Mean2, double SquareDiff1, double SquareDiff2, double ProductDiff)
        {
            /// <summary>
            /// Are all sums numbers?
            /// </summary>
            internal bool IsFinite => double.IsFinite(SquareDiff1) && double.IsFinite(SquareDiff2) && double.IsFinite(ProductDiff);

            /// <summary>
            /// Create a sample from the pairs of two arrays.
            /// </summary>
            internal static OneOf<PairedSample, XLError> Create(CalcContext ctx, Array array1, Array array2)
            {
                if (GetErrorOfSingleValue(array1) is { } error1)
                    return error1;

                if (GetErrorOfSingleValue(array2) is { } error2)
                    return error2;

                if (!GetPairs(ctx, array1, array2).TryPickT0(out var pairs, out var error))
                    return error;

                if (pairs.Count == 0)
                    return default(PairedSample);

                var (sum1, sum2) = (0d, 0d);
                foreach (var (number1, number2) in pairs)
                {
                    sum1 = RegisterMath.Add(sum1, number1);
                    sum2 = RegisterMath.Add(sum2, number2);
                }

                var mean1 = Divide(sum1, pairs.Count);
                var mean2 = Divide(sum2, pairs.Count);
                var (squareDiff1, squareDiff2, productDiff) = (0d, 0d, 0d);
                foreach (var (number1, number2) in pairs)
                {
                    var diff1 = RegisterMath.Subtract(number1, mean1);
                    var diff2 = RegisterMath.Subtract(number2, mean2);
                    squareDiff1 = RegisterMath.Add(squareDiff1, Multiply(diff1, diff1));
                    squareDiff2 = RegisterMath.Add(squareDiff2, Multiply(diff2, diff2));
                    productDiff = RegisterMath.Add(productDiff, Multiply(diff1, diff2));
                }

                return new PairedSample(pairs.Count, mean1, mean2, squareDiff1, squareDiff2, productDiff);
            }

            /// <summary>
            /// Get the correlation from the covariance and the variances.
            /// </summary>
            /// <param name="divisor">The divisor of the covariance and of the variances.</param>
            internal ScalarValue GetCorrelation(int divisor)
            {
                // The quotient is 0 for an infinite sum of squares, and that is not the result.
                if (!IsFinite)
                    return XLError.NumberInvalid;

                // A list without a variance has no correlation.
                if (SquareDiff1 == 0 || SquareDiff2 == 0)
                    return XLError.DivisionByZero;

                var deviation1 = RegisterMath.Sqrt(Divide(SquareDiff1, divisor));
                var deviation2 = RegisterMath.Sqrt(Divide(SquareDiff2, divisor));
                return Divide(Divide(ProductDiff, divisor), Multiply(deviation1, deviation2));
            }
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

        internal readonly record struct ValuesState(List<double> Values) : ITallyState<ValuesState>
        {
            public ValuesState Tally(double number)
            {
                Values.Add(number);
                return new ValuesState(Values);
            }
        }

        private readonly record struct CountState(long Count) : ITallyState<CountState>
        {
            public CountState Tally(double number) => new(Count + 1);
        }
    }
}
