using System;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that find a line or an exponential curve through points with the method of least squares.
/// </summary>
internal static class Regression
{
    private const FunctionFlags ArrayFlags = FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("GROWTH", 1, 4, Growth, ArrayFlags, AllowRange.Only, 0, 1, 2); // Returns values along an exponential trend
        ce.RegisterFunction("LINEST", 1, 4, LinEst, ArrayFlags, AllowRange.Only, 0, 1); // Returns the parameters of a linear trend
        ce.RegisterFunction("LOGEST", 1, 4, LogEst, ArrayFlags, AllowRange.Only, 0, 1); // Returns the parameters of an exponential trend
        ce.RegisterFunction("TREND", 1, 4, Trend, ArrayFlags, AllowRange.Only, 0, 1, 2); // Returns values along a linear trend
    }

    private static AnyValue LinEst(CalcContext ctx, Span<AnyValue> args) => GetParameters(ctx, args, false);

    private static AnyValue LogEst(CalcContext ctx, Span<AnyValue> args) => GetParameters(ctx, args, true);

    private static AnyValue Trend(CalcContext ctx, Span<AnyValue> args) => GetValues(ctx, args, false);

    private static AnyValue Growth(CalcContext ctx, Span<AnyValue> args) => GetValues(ctx, args, true);

    private static AnyValue GetParameters(CalcContext ctx, Span<AnyValue> args, bool isExponential)
    {
        if (!TryGetLogical(ctx, args, 2, true, out var hasConstant, out var error) ||
            !TryGetLogical(ctx, args, 3, false, out var hasStatistics, out error) ||
            !TryGetPoints(ctx, args, isExponential, out var points, out error))
            return error;

        var model = Model.Create(ctx, points, hasConstant);
        var variableCount = model.Coefficients.Length;
        var result = ctx.AllocateArray<ScalarValue>(hasStatistics ? 5 : 1, variableCount + 1);
        for (var i = 0; i < variableCount; ++i)
            result[0, variableCount - 1 - i] = GetCoefficient(model.Coefficients[i]);

        result[0, variableCount] = GetCoefficient(model.Constant);
        if (hasStatistics)
        {
            for (var row = 2; row < 5; ++row)
            {
                for (var column = 2; column <= variableCount; ++column)
                    result[row, column] = XLError.NoValueAvailable;
            }

            for (var i = 0; i < variableCount; ++i)
                result[1, variableCount - 1 - i] = ToFinite(model.StandardErrors[i]);

            result[1, variableCount] = hasConstant ? ToFinite(model.ConstantStandardError) : XLError.NoValueAvailable;
            result[2, 0] = ToFinite(model.Determination);
            result[2, 1] = ToFinite(model.StandardError);
            result[3, 0] = ToFinite(model.FStatistic);
            result[3, 1] = model.DegreesOfFreedom;
            result[4, 0] = ToFinite(model.RegressionSquares);
            result[4, 1] = ToFinite(model.ResidualSquares);
        }

        return new ConstArray(result);

        ScalarValue GetCoefficient(double value) => ToFinite(isExponential ? Math.Exp(value) : value);
    }

    private static AnyValue GetValues(CalcContext ctx, Span<AnyValue> args, bool isExponential)
    {
        if (!TryGetLogical(ctx, args, 3, true, out var hasConstant, out var error) ||
            !TryGetPoints(ctx, args, isExponential, out var points, out error))
            return error;

        var newX = points.X;
        if (HasArgument(args, 2) && !TryGetNumbers(ctx, args[2], out newX, out error))
            return error;

        // The new values have the same direction as the known values. One variable can have any shape.
        var variableCount = points.VariableCount;
        var (rows, columns) = points.Layout switch
        {
            Layout.Columns => (newX.GetLength(0), 1),
            Layout.Rows => (1, newX.GetLength(1)),
            _ => (newX.GetLength(0), newX.GetLength(1))
        };
        if ((points.Layout == Layout.Columns && newX.GetLength(1) != variableCount) ||
            (points.Layout == Layout.Rows && newX.GetLength(0) != variableCount))
            return XLError.CellReference;

        var model = Model.Create(ctx, points, hasConstant);
        var result = ctx.AllocateArray<ScalarValue>(rows, columns);
        for (var row = 0; row < rows; ++row)
        {
            for (var column = 0; column < columns; ++column)
            {
                ctx.ThrowIfCancelled();

                // Use the means, not the constant. The constant can lose digits when the values are far from 0.
                var value = model.MeanY;
                for (var i = 0; i < variableCount; ++i)
                {
                    var x = points.Layout switch
                    {
                        Layout.Columns => newX[row, i],
                        Layout.Rows => newX[i, column],
                        _ => newX[row, column]
                    };
                    value += model.Coefficients[i] * (x - model.MeansX[i]);
                }

                result[row, column] = ToFinite(isExponential ? Math.Exp(value) : value);
            }
        }

        return new ConstArray(result);
    }

    /// <summary>
    /// Get the item of an array. A cell can't have a number that is not finite.
    /// </summary>
    private static ScalarValue ToFinite(double value) => double.IsFinite(value) ? value : XLError.NumberInvalid;

    private static bool HasArgument(Span<AnyValue> args, int index) => index < args.Length && !args[index].IsBlank;

    private static bool TryGetLogical(CalcContext ctx, Span<AnyValue> args, int index, bool defaultValue, out bool value, out XLError error)
    {
        value = defaultValue;
        error = default;
        return !HasArgument(args, index) || CoerceToLogical(args[index], ctx).TryPickT0(out value, out error);
    }

    /// <summary>
    /// Get all numbers of an argument. Unlike other functions, a regression does not skip a value that is not a number.
    /// </summary>
    private static bool TryGetNumbers(CalcContext ctx, AnyValue arg, out double[,] numbers, out XLError error)
    {
        var array = arg.TryPickSingleOrMultiValue(out var scalar, out var multi, ctx)
            ? new ScalarArray(scalar, 1, 1)
            : multi;
        numbers = new double[0, 0];
        error = default;

        // Allocate the memory only if the values are numbers. A full column usually has blank cells.
        for (var pass = 0; pass < 2; ++pass)
        {
            for (var row = 0; row < array.Height; ++row)
            {
                for (var column = 0; column < array.Width; ++column)
                {
                    ctx.ThrowIfCancelled();
                    var value = array[row, column];
                    if (!value.TryPickNumber(out var number))
                    {
                        error = value.TryPickError(out var valueError) ? valueError : XLError.IncompatibleValue;
                        return false;
                    }

                    if (pass == 1)
                        numbers[row, column] = number;
                }
            }

            if (pass == 0)
                numbers = ctx.AllocateArray<double>(array.Height, array.Width);
        }

        return true;
    }

    private static bool TryGetPoints(CalcContext ctx, Span<AnyValue> args, bool isExponential, out Points points, out XLError error)
    {
        points = default;
        if (!TryGetNumbers(ctx, args[0], out var y, out error))
            return false;

        var height = y.GetLength(0);
        var width = y.GetLength(1);
        if (isExponential)
        {
            for (var row = 0; row < height; ++row)
            {
                for (var column = 0; column < width; ++column)
                {
                    if (y[row, column] <= 0)
                    {
                        error = XLError.NumberInvalid;
                        return false;
                    }

                    y[row, column] = Math.Log(y[row, column]);
                }
            }
        }

        double[,] x;
        if (!HasArgument(args, 1))
        {
            // The default values are 1, 2, 3, ...
            x = ctx.AllocateArray<double>(height, width);
            for (var i = 0; i < x.Length; ++i)
                x[i / width, i % width] = i + 1;
        }
        else if (!TryGetNumbers(ctx, args[1], out x, out error))
        {
            return false;
        }

        if (x.GetLength(0) == height && x.GetLength(1) == width)
        {
            points = new Points(y, x, Layout.OneVariable, 1);
        }
        else if (width == 1 && x.GetLength(0) == height)
        {
            points = new Points(y, x, Layout.Columns, x.GetLength(1));
        }
        else if (height == 1 && x.GetLength(1) == width)
        {
            points = new Points(y, x, Layout.Rows, x.GetLength(0));
        }
        else
        {
            error = XLError.CellReference;
            return false;
        }

        return true;
    }

    /// <summary>
    /// The position of the variables in the array of the x-values.
    /// </summary>
    private enum Layout
    {
        /// <summary>
        /// All values belong to one variable.
        /// </summary>
        OneVariable,

        /// <summary>
        /// Each column has the values of one variable.
        /// </summary>
        Columns,

        /// <summary>
        /// Each row has the values of one variable.
        /// </summary>
        Rows
    }

    private readonly record struct Points(double[,] Y, double[,] X, Layout Layout, int VariableCount);

    /// <summary>
    /// The linear function with the smallest sum of squares of the differences between the function and the points.
    /// </summary>
    private sealed class Model
    {
        /// <summary>
        /// A column of <c>x</c> is redundant if the part that the other columns do not explain is smaller than this
        /// part of the column.
        /// </summary>
        private const double MaxRedundantPart = 1e-10;

        private Model(int variableCount)
        {
            Coefficients = new double[variableCount];
            StandardErrors = new double[variableCount];
            MeansX = new double[variableCount];
        }

        /// <summary>
        /// The factors of the variables. The factor of a redundant variable is 0.
        /// </summary>
        internal double[] Coefficients { get; }

        internal double[] StandardErrors { get; }

        /// <summary>
        /// The means of the variables, or 0 without a constant.
        /// </summary>
        internal double[] MeansX { get; }

        /// <summary>
        /// The mean of <c>y</c>, or 0 without a constant.
        /// </summary>
        internal double MeanY { get; private set; }

        internal double Constant { get; private set; }

        internal double ConstantStandardError { get; private set; }

        /// <summary>
        /// The standard error of <c>y</c>.
        /// </summary>
        internal double StandardError { get; private set; }

        /// <summary>
        /// The coefficient of determination.
        /// </summary>
        internal double Determination { get; private set; }

        internal double FStatistic { get; private set; }

        internal double RegressionSquares { get; private set; }

        internal double ResidualSquares { get; private set; }

        internal int DegreesOfFreedom { get; private set; }

        internal static Model Create(CalcContext ctx, Points points, bool hasConstant)
        {
            // The method is a QR decomposition with the modified Gram-Schmidt process. Each step takes the column with the
            // largest remainder, so only redundant columns stay at the end. The scales keep the squares of large and small
            // numbers in the range of a double.
            var variableCount = points.VariableCount;
            var model = new Model(variableCount);
            var y = new double[points.Y.Length];
            var width = points.Y.GetLength(1);
            for (var i = 0; i < y.Length; ++i)
                y[i] = points.Y[i / width, i % width];

            var scaleY = Scale(y);
            model.MeanY = hasConstant ? Center(y) : 0;
            var scales = new double[variableCount];
            var columns = new double[variableCount][];
            var minSquares = new double[variableCount];
            for (var j = 0; j < variableCount; ++j)
            {
                ctx.ThrowIfCancelled();
                var column = new double[y.Length];
                for (var i = 0; i < y.Length; ++i)
                {
                    column[i] = points.Layout switch
                    {
                        Layout.Columns => points.X[i, j],
                        Layout.Rows => points.X[j, i],
                        _ => points.X[i / width, i % width]
                    };
                }

                scales[j] = Scale(column);
                model.MeansX[j] = hasConstant ? Center(column) : 0;
                columns[j] = column;
                minSquares[j] = MaxRedundantPart * MaxRedundantPart * Multiply(column, column);
            }

            // The columns of the used variables become orthogonal. The upper triangular matrix has the products.
            var order = new int[variableCount];
            for (var j = 0; j < variableCount; ++j)
                order[j] = j;

            var triangle = new double[variableCount, variableCount];
            var projections = new double[variableCount];
            var residuals = (double[])y.Clone();
            var regressionSquares = 0d;
            var used = 0;
            for (; used < variableCount; ++used)
            {
                var (best, bestSquares, bestLength) = (-1, 0d, -1d);
                for (var k = used; k < variableCount; ++k)
                {
                    var squares = Multiply(columns[order[k]], columns[order[k]]);

                    // Compare the remainders in the units of the arguments.
                    var length = Math.Sqrt(squares) * scales[order[k]];
                    if (squares > minSquares[order[k]] && length > bestLength)
                        (best, bestSquares, bestLength) = (k, squares, length);
                }

                if (best < 0)
                    break;

                (order[used], order[best]) = (order[best], order[used]);
                for (var i = 0; i < used; ++i)
                    (triangle[i, used], triangle[i, best]) = (triangle[i, best], triangle[i, used]);

                var column = columns[order[used]];
                triangle[used, used] = 1;
                for (var k = used + 1; k < variableCount; ++k)
                {
                    ctx.ThrowIfCancelled();
                    triangle[used, k] = Subtract(columns[order[k]], column, bestSquares);
                }

                projections[used] = Subtract(residuals, column, bestSquares);
                regressionSquares += projections[used] * projections[used] * bestSquares;
                minSquares[order[used]] = bestSquares;
            }

            model.DegreesOfFreedom = y.Length - used - (hasConstant ? 1 : 0);

            // Without degrees of freedom, the function goes through all points. The residuals are only rounding errors.
            var residualSquares = model.DegreesOfFreedom == 0 ? 0 : Multiply(residuals, residuals);
            model.StandardError = model.DegreesOfFreedom == 0 ? 0 : Math.Sqrt(residualSquares / model.DegreesOfFreedom);

            var total = regressionSquares + residualSquares;
            model.Determination = total == 0 ? 1 : regressionSquares / total;
            model.FStatistic = regressionSquares / used / (model.StandardError * model.StandardError);

            model.Constant = model.MeanY;
            for (var j = used - 1; j >= 0; --j)
            {
                var coefficient = projections[j];
                for (var k = j + 1; k < used; ++k)
                    coefficient -= triangle[j, k] * model.Coefficients[order[k]];

                model.Coefficients[order[j]] = coefficient;
                model.Constant -= coefficient * model.MeansX[order[j]];
            }

            SetStandardErrors();

            // Go back to the units of the arguments. The values of a redundant variable stay 0, also if a ratio is infinite.
            for (var j = 0; j < variableCount; ++j)
            {
                model.MeansX[j] *= scales[j];
                if (model.Coefficients[j] != 0)
                    model.Coefficients[j] *= scaleY / scales[j];

                if (model.StandardErrors[j] != 0)
                    model.StandardErrors[j] *= scaleY / scales[j];
            }

            model.MeanY *= scaleY;
            model.Constant *= scaleY;
            model.ConstantStandardError *= scaleY;
            model.StandardError *= scaleY;
            model.RegressionSquares = regressionSquares * scaleY * scaleY;
            model.ResidualSquares = residualSquares * scaleY * scaleY;
            return model;

            void SetStandardErrors()
            {
                // The rows of the inverse matrix of the triangle.
                var row = new double[used];
                var constantRow = new double[used];
                for (var j = 0; j < used; ++j)
                {
                    ctx.ThrowIfCancelled();
                    var sum = 0d;
                    for (var k = j; k < used; ++k)
                    {
                        var item = k == j ? 1d : 0d;
                        for (var i = j; i < k; ++i)
                            item -= row[i] * triangle[i, k];

                        row[k] = item;
                        sum += item * item / minSquares[order[k]];
                        constantRow[k] += item * model.MeansX[order[j]];
                    }

                    model.StandardErrors[order[j]] = model.StandardError * Math.Sqrt(sum);
                }

                var constantSum = 1d / y.Length;
                for (var k = 0; k < used; ++k)
                    constantSum += constantRow[k] * constantRow[k] / minSquares[order[k]];

                model.ConstantStandardError = model.StandardError * Math.Sqrt(constantSum);
            }
        }

        /// <summary>
        /// Divide the values by a power of 2, so the largest value is near 1. A power of 2 does not change the digits.
        /// </summary>
        /// <returns>The power of 2.</returns>
        private static double Scale(double[] values)
        {
            var max = 0d;
            foreach (var value in values)
                max = Math.Max(max, Math.Abs(value));

            // The exponent of 0 is not a number of a double, and the reciprocal of the smallest numbers is infinite.
            if (max == 0)
                return 1;

            var scale = Math.ScaleB(1, Math.Max(Math.ILogB(max), -1022));
            for (var i = 0; i < values.Length; ++i)
                values[i] /= scale;

            return scale;
        }

        /// <summary>
        /// Subtract the mean from the values.
        /// </summary>
        private static double Center(double[] values)
        {
            var sum = 0d;
            var areEqual = true;
            foreach (var value in values)
            {
                sum += value;
                areEqual = areEqual && value == values[0];
            }

            // The mean of equal numbers can differ from the numbers in the last digit. Use the number itself.
            var mean = areEqual ? values[0] : sum / values.Length;
            for (var i = 0; i < values.Length; ++i)
                values[i] -= mean;

            return mean;
        }

        private static double Multiply(double[] values1, double[] values2)
        {
            var sum = 0d;
            for (var i = 0; i < values1.Length; ++i)
                sum += values1[i] * values2[i];

            return sum;
        }

        /// <summary>
        /// Subtract the part of the values that a column explains.
        /// </summary>
        /// <returns>The factor of the column.</returns>
        private static double Subtract(double[] values, double[] column, double columnSquares)
        {
            var factor = Multiply(values, column) / columnSquares;
            for (var i = 0; i < values.Length; ++i)
                values[i] -= factor * column[i];

            return factor;
        }
    }
}
