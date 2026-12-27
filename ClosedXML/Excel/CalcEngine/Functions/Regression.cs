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
        if (!TryCheckValues(ctx, args, 2, out var error) ||
            !TryGetSamples(ctx, args, out var samples, out error) ||
            !TryGetLogical(ctx, args, 2, true, out var hasConstant, out error) ||
            !TryGetLogical(ctx, args, 3, false, out var hasStatistics, out error) ||
            !TryGetPoints(ctx, samples, hasConstant, isExponential, out var points, out error))
            return error;

        var model = CreateModel(ctx, points, hasConstant, isExponential);
        if (model is null)
            return XLError.NumberInvalid;

        var variableCount = model.Coefficients.Length;
        var result = ctx.AllocateArray<ScalarValue>(hasStatistics ? 5 : 1, variableCount + 1);
        for (var i = 0; i < variableCount; ++i)
            result[0, variableCount - 1 - i] = GetCoefficient(model.Coefficients[i]);

        result[0, variableCount] = GetCoefficient(model.Constant);
        if (hasStatistics)
        {
            var statistics = model.GetStatistics(ctx);
            for (var row = 2; row < 5; ++row)
            {
                for (var column = 2; column <= variableCount; ++column)
                    result[row, column] = XLError.NoValueAvailable;
            }

            for (var i = 0; i < variableCount; ++i)
                result[1, variableCount - 1 - i] = ToFinite(statistics.StandardErrors[i]);

            result[1, variableCount] = hasConstant ? ToFinite(statistics.ConstantStandardError) : XLError.NoValueAvailable;
            result[2, 0] = ToFinite(statistics.Determination);
            result[2, 1] = ToFinite(statistics.StandardError);
            result[3, 0] = ToFinite(statistics.FStatistic);
            result[3, 1] = statistics.DegreesOfFreedom;
            result[4, 0] = ToFinite(statistics.RegressionSquares);
            result[4, 1] = ToFinite(statistics.ResidualSquares);
        }

        return new ConstArray(result);

        ScalarValue GetCoefficient(double value) => ToFinite(isExponential ? RegisterMath.Exp(value) : value);
    }

    private static AnyValue GetValues(CalcContext ctx, Span<AnyValue> args, bool isExponential)
    {
        if (!TryCheckValues(ctx, args, 3, out var error) ||
            !TryGetSamples(ctx, args, out var samples, out error) ||
            !TryGetLogical(ctx, args, 3, true, out var hasConstant, out error) ||
            !TryGetPoints(ctx, samples, hasConstant, isExponential, out var points, out error))
            return error;

        // Excel reads the new values after the fit.
        var model = CreateModel(ctx, points, hasConstant, isExponential);
        if (model is null)
            return XLError.NumberInvalid;

        // The new values have the same direction as the known values. One variable can have any shape.
        var variableCount = points.VariableCount;
        var newX = points.X;
        if (HasArgument(args, 2))
        {
            var newValues = GetArray(ctx, args[2]);
            if (args[2].IsUnion ||
                (points.Layout == Layout.Columns && newValues.Width != variableCount) ||
                (points.Layout == Layout.Rows && newValues.Height != variableCount))
                return XLError.CellReference;

            if (!TryGetNumbers(ctx, newValues, false, out newX, out error))
                return error;
        }

        var (rows, columns) = points.Layout switch
        {
            Layout.Columns => (newX.GetLength(0), 1),
            Layout.Rows => (1, newX.GetLength(1)),
            _ => (newX.GetLength(0), newX.GetLength(1))
        };

        var result = ctx.AllocateArray<ScalarValue>(rows, columns);
        for (var row = 0; row < rows; ++row)
        {
            for (var column = 0; column < columns; ++column)
            {
                ctx.ThrowIfCancelled();

                // Excel multiplies the powers. It does not calculate the exponential of the sum.
                var value = isExponential ? 1d : 0d;
                for (var i = 0; i < variableCount; ++i)
                {
                    var x = points.Layout switch
                    {
                        Layout.Columns => newX[row, i],
                        Layout.Rows => newX[i, column],
                        _ => newX[row, column]
                    };
                    var term = RegisterMath.Multiply(model.Coefficients[i], x);
                    value = isExponential
                        ? XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(value, RegisterMath.Exp(term)))
                        : RegisterMath.Add(value, XLMath.ToZeroIfSubnormal(term));
                }

                result[row, column] = ToFinite(isExponential
                    ? XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(RegisterMath.Exp(model.Constant), value))
                    : RegisterMath.Add(value, model.Constant));
            }
        }

        return new ConstArray(result);
    }

    private static LeastSquares? CreateModel(CalcContext ctx, Points points, bool hasConstant, bool isExponential)
    {
        var width = points.Y.GetLength(1);
        var y = ctx.AllocateArray<double>(points.Y.Length);
        for (var i = 0; i < y.Length; ++i)
        {
            var value = points.Y[i / width, i % width];
            y[i] = isExponential ? ElementaryMath.Log(value) : value;
        }

        var columns = ctx.AllocateArray<double>(points.VariableCount + (hasConstant ? 1 : 0), y.Length);
        for (var j = 0; j < points.VariableCount; ++j)
        {
            ctx.ThrowIfCancelled();
            for (var i = 0; i < y.Length; ++i)
            {
                columns[j, i] = points.Layout switch
                {
                    Layout.Columns => points.X[i, j],
                    Layout.Rows => points.X[j, i],
                    _ => points.X[i / width, i % width]
                };
            }
        }

        // Only the functions of an exponential curve have an error for a sum of values that is not finite.
        return LeastSquares.Create(ctx, y, columns, hasConstant, allowsOverflow: !isExponential);
    }

    /// <summary>
    /// Get the item of an array. A cell can't have a number that is not finite.
    /// </summary>
    private static ScalarValue ToFinite(double value) => double.IsFinite(value) ? value : XLError.NumberInvalid;

    private static bool HasArgument(Span<AnyValue> args, int index) => index < args.Length && !args[index].IsBlank;

    /// <summary>
    /// Check the values that are in the formula. The first one that is not valid gives the result, before Excel reads a cell.
    /// </summary>
    /// <param name="ctx">The context of the calculation.</param>
    /// <param name="args">The arguments of the function.</param>
    /// <param name="firstLogical">The index of the first argument that is a logical value.</param>
    /// <param name="error">The error of the argument.</param>
    private static bool TryCheckValues(CalcContext ctx, Span<AnyValue> args, int firstLogical, out XLError error)
    {
        error = XLError.IncompatibleValue;
        if (args[0].IsBlank)
            return false;

        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].TryPickError(out error))
                return false;

            if (i >= firstLogical && args[i].IsText && !CoerceToLogical(args[i], ctx).TryPickT0(out _, out error))
                return false;
        }

        return true;
    }

    private static bool TryGetLogical(CalcContext ctx, Span<AnyValue> args, int index, bool defaultValue, out bool value, out XLError error)
    {
        value = defaultValue;

        // Excel does not return the error of a cell.
        error = XLError.IncompatibleValue;
        return !HasArgument(args, index) || CoerceToLogical(args[index], ctx).TryPickT0(out value, out _);
    }

    private static Array GetArray(CalcContext ctx, in AnyValue arg)
    {
        return arg.TryPickSingleOrMultiValue(out var scalar, out var multi, ctx) ? new ScalarArray(scalar, 1, 1) : multi;
    }

    /// <summary>
    /// Get the known values of the function. Excel compares their sizes before it checks if they are numbers.
    /// </summary>
    private static bool TryGetSamples(CalcContext ctx, Span<AnyValue> args, out Samples samples, out XLError error)
    {
        samples = default;
        error = XLError.CellReference;
        if (args[0].IsUnion || (HasArgument(args, 1) && args[1].IsUnion))
            return false;

        var y = GetArray(ctx, args[0]);
        if (!HasArgument(args, 1))
        {
            samples = new Samples(y, null, Layout.OneVariable, 1);
            return true;
        }

        var x = GetArray(ctx, args[1]);
        if (x.Height == y.Height && x.Width == y.Width)
            samples = new Samples(y, x, Layout.OneVariable, 1);
        else if (y.Width == 1 && x.Height == y.Height)
            samples = new Samples(y, x, Layout.Columns, x.Width);
        else if (y.Height == 1 && x.Width == y.Width)
            samples = new Samples(y, x, Layout.Rows, x.Height);
        else
            return false;

        return true;
    }

    /// <summary>
    /// Get the numbers of the known values.
    /// </summary>
    private static bool TryGetPoints(CalcContext ctx, Samples samples, bool hasConstant, bool isExponential, out Points points, out XLError error)
    {
        // This is the largest number of coefficients in Excel.
        const int maxCoefficients = 65;
        points = default;
        error = XLError.CellReference;
        var (yValues, xValues, layout, variableCount) = samples;
        if (variableCount + (hasConstant ? 1 : 0) > maxCoefficients)
            return false;

        double[,] x;
        if (xValues is null)
        {
            // The default values are 1, 2, 3, ... Allocate their memory after the check of the y-values.
            x = new double[0, 0];
        }
        else if (!TryGetNumbers(ctx, xValues, false, out x, out error))
        {
            return false;
        }

        if (!TryGetNumbers(ctx, yValues, isExponential, out var y, out error))
            return false;

        if (xValues is null)
        {
            var width = yValues.Width;
            x = ctx.AllocateArray<double>(yValues.Height, width);
            for (var i = 0; i < x.Length; ++i)
                x[i / width, i % width] = i + 1;
        }

        points = new Points(y, x, layout, variableCount);
        return true;
    }

    /// <summary>
    /// Get all numbers of an argument. Unlike other functions, a regression does not skip a value that is not a number.
    /// </summary>
    /// <param name="ctx">The context of the calculation.</param>
    /// <param name="array">The values of the argument.</param>
    /// <param name="isPositive">Is a number that is not positive an error?</param>
    /// <param name="numbers">The numbers of the argument.</param>
    /// <param name="error">The error of the first value that is not valid.</param>
    private static bool TryGetNumbers(CalcContext ctx, Array array, bool isPositive, out double[,] numbers, out XLError error)
    {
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
                        // Excel does not return the error of a cell.
                        error = XLError.IncompatibleValue;
                        return false;
                    }

                    if (isPositive && number <= 0)
                    {
                        error = XLError.NumberInvalid;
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

    /// <summary>
    /// The known values before the check of the numbers. <c>X</c> is <c>null</c> if the argument is not in the formula.
    /// </summary>
    private readonly record struct Samples(Array Y, Array? X, Layout Layout, int VariableCount);

    private readonly record struct Points(double[,] Y, double[,] X, Layout Layout, int VariableCount);
}
