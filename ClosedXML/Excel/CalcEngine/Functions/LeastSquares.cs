using System;
using System.Runtime.InteropServices;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The linear function with the smallest sum of squares of the differences between the function and the points.
/// </summary>
/// <remarks>
/// Excel uses a QR decomposition with the reflections of Householder. Each step takes the variable with the largest remainder.
/// Excel stores the result of each operation as a <see cref="double"/>. A result that is not finite becomes 0.
/// </remarks>
internal sealed class LeastSquares
{
    /// <summary>
    /// A variable is redundant if the part of its sum of squares that the other variables do not explain is smaller than this
    /// part.
    /// </summary>
    private const double MaxRedundantPart = 1.0 / (1L << 41);

    /// <summary>
    /// The values of the variables. Each row has the values of one variable, so they are next to each other. With a constant,
    /// the last row is the number 1 for each point. The decomposition changes the first items of a row to a column of the
    /// triangular matrix.
    /// </summary>
    private readonly double[,] _columns;

    /// <summary>
    /// The columns in the order of the steps.
    /// </summary>
    private readonly int[] _order;

    /// <summary>
    /// The diagonal of the triangular matrix.
    /// </summary>
    private readonly double[] _diagonal;

    /// <summary>
    /// The y-values. With a constant, they are the differences from the mean.
    /// </summary>
    private readonly double[] _y;

    /// <summary>
    /// The y-values after the reflections. The items after the used columns are the residuals.
    /// </summary>
    private readonly double[] _target;

    private readonly double[] _means;

    /// <summary>
    /// The number of columns that the function uses, with the column of the constant.
    /// </summary>
    private int _usedColumns;

    private LeastSquares(CalcContext ctx, double[,] columns, double[] y, int variableCount, bool hasConstant)
    {
        _columns = columns;
        _y = y;
        HasConstant = hasConstant;
        Coefficients = ctx.AllocateArray<double>(variableCount);
        _means = ctx.AllocateArray<double>(variableCount);
        _target = ctx.AllocateArray<double>(y.Length);
        _order = ctx.AllocateArray<int>(columns.GetLength(0));
        _diagonal = ctx.AllocateArray<double>(_order.Length);
    }

    /// <summary>
    /// The factors of the variables. The factor of a redundant variable is 0.
    /// </summary>
    internal double[] Coefficients { get; }

    internal double Constant { get; private set; }

    private bool HasConstant { get; }

    private int VariableCount => Coefficients.Length;

    /// <summary>
    /// Find the function.
    /// </summary>
    /// <param name="ctx">The context of the calculation.</param>
    /// <param name="y">The y-values. The method changes them.</param>
    /// <param name="columns">
    /// The x-values. Each row has the values of one variable. With a constant, there is one more row. The method changes them.
    /// </param>
    /// <param name="hasConstant">Does the function have a constant?</param>
    /// <param name="allowsOverflow">Is a sum of values that is not finite 0? Otherwise there is no function.</param>
    /// <returns>The function, or <see langword="null"/> if there is no function.</returns>
    internal static LeastSquares? Create(CalcContext ctx, double[] y, double[,] columns, bool hasConstant, bool allowsOverflow)
    {
        var model = new LeastSquares(ctx, columns, y, columns.GetLength(0) - (hasConstant ? 1 : 0), hasConstant);
        if (!model.TryCenter(allowsOverflow, out var meanY))
            return null;

        model.Decompose(ctx);
        model.SetCoefficients(ctx, meanY);
        return model;
    }

    /// <summary>
    /// Subtract the means if the function has a constant.
    /// </summary>
    private bool TryCenter(bool allowsOverflow, out double meanY)
    {
        meanY = 0;
        for (var i = 0; i < VariableCount; ++i)
        {
            var column = GetColumn(i);
            if (!TryGetMean(column, allowsOverflow, out _means[i]))
                return false;

            if (HasConstant)
                SubtractMean(column, _means[i]);
        }

        if (HasConstant)
        {
            if (!TryGetMean(_y, allowsOverflow, out meanY))
                return false;

            SubtractMean(_y, meanY);
            GetColumn(VariableCount).Fill(1);
        }

        _y.CopyTo(_target, 0);
        return true;

        static bool TryGetMean(ReadOnlySpan<double> values, bool allowsOverflow, out double mean)
        {
            var sum = 0d;
            mean = 0;
            foreach (var value in values)
            {
                var next = RegisterMath.Add(sum, value);
                if (!allowsOverflow && !double.IsFinite(next))
                    return false;

                sum = ToFinite(next);
            }

            mean = Divide(sum, values.Length);
            return true;
        }

        static void SubtractMean(Span<double> values, double mean)
        {
            foreach (ref var value in values)
                value = ToFinite(RegisterMath.Subtract(value, mean));
        }
    }

    private void Decompose(CalcContext ctx)
    {
        // Excel adds the column of the constant at the end and then exchanges it with the first column. The order has an effect
        // if two columns have the same remainder.
        for (var i = 0; i < _order.Length; ++i)
            _order[i] = i;
        if (HasConstant)
            (_order[0], _order[^1]) = (_order[^1], _order[0]);

        var squares = ctx.AllocateArray<double>(_order.Length);
        var areAllSmall = true;
        for (var i = 0; i < squares.Length; ++i)
        {
            squares[i] = GetSquareSum(GetColumn(i));
            areAllSmall = areAllSmall && squares[i] <= MaxRedundantPart;
        }

        // Without a constant, Excel has no function for very small numbers.
        if (!HasConstant && areAllSmall && GetSquareSum(_target) <= MaxRedundantPart)
            return;

        var maxColumns = Math.Min(_order.Length, _y.Length);
        for (; _usedColumns < maxColumns; ++_usedColumns)
        {
            ctx.ThrowIfCancelled();
            var step = _usedColumns;
            var isConstant = _order[step] == VariableCount;
            if (!isConstant && !TrySelectVariable(step, squares))
                return;

            var column = GetColumn(_order[step])[step..];
            var norm = RegisterMath.Sqrt(GetSquareSum(column));
            var diagonal = column[0] > 0 ? -norm : norm;
            var first = RegisterMath.Subtract(column[0], diagonal);
            var lengthSquare = ToFinite(RegisterMath.Add(GetSquareSum(column[1..]), Multiply(first, first)));
            if (!isConstant && lengthSquare < RegisterMath.Multiply(squares[_order[step]], MaxRedundantPart))
                return;

            _diagonal[step] = diagonal;
            if (lengthSquare == 0)
                continue;

            column[0] = first;
            for (var i = step + 1; i < _order.Length; ++i)
                Reflect(GetColumn(_order[i])[step..], column, lengthSquare);

            Reflect(_target.AsSpan(step), column, lengthSquare);
        }
    }

    /// <summary>
    /// Move the variable with the largest remainder to the current step.
    /// </summary>
    /// <returns>Is there a variable that is not redundant?</returns>
    private bool TrySelectVariable(int step, double[] squares)
    {
        var best = step;
        var largest = 0d;
        var hasVariable = false;
        for (var i = step; i < _order.Length; ++i)
        {
            // Excel subtracts the explained part from the first sum of squares. It does not add the squares of the remainder.
            var square = squares[_order[i]];
            var remainder = square;
            foreach (var item in GetColumn(_order[i])[..step])
                remainder = ToFinite(RegisterMath.Subtract(remainder, Multiply(item, item)));

            hasVariable = hasVariable || remainder >= RegisterMath.Multiply(square, MaxRedundantPart);
            if (remainder > largest)
                (best, largest) = (i, remainder);
        }

        if (hasVariable)
            (_order[step], _order[best]) = (_order[best], _order[step]);

        return hasVariable;
    }

    /// <summary>
    /// Subtract two times the projection of the values on the vector.
    /// </summary>
    private static void Reflect(Span<double> values, ReadOnlySpan<double> vector, double lengthSquare)
    {
        var product = 0d;
        for (var i = 0; i < values.Length; ++i)
            product = ToFinite(RegisterMath.Add(product, Multiply(vector[i], values[i])));

        var factor = Divide(ToFinite(2 * product), lengthSquare);
        for (var i = 0; i < values.Length; ++i)
            values[i] = ToFinite(RegisterMath.Subtract(values[i], Multiply(factor, vector[i])));
    }

    private void SetCoefficients(CalcContext ctx, double meanY)
    {
        // The coefficients in the order of the steps. The first one belongs to the constant.
        Span<double> solution = ctx.AllocateArray<double>(_usedColumns);
        for (var row = _usedColumns - 1; row >= 0; --row)
        {
            var sum = 0d;
            for (var column = _usedColumns - 1; column > row; --column)
                sum = RegisterMath.Add(sum, Multiply(GetColumn(_order[column])[row], solution[column]));

            solution[row] = _diagonal[row] == 0 ? 0 : Divide(RegisterMath.Subtract(_target[row], sum), _diagonal[row]);
            if (_order[row] < VariableCount)
                Coefficients[_order[row]] = solution[row];
        }

        if (!HasConstant)
            return;

        Constant = meanY;
        for (var i = 0; i < VariableCount; ++i)
            Constant = ToFinite(RegisterMath.Subtract(Constant, Multiply(Coefficients[i], _means[i])));
    }

    /// <summary>
    /// Get the statistics of the function.
    /// </summary>
    internal Statistics GetStatistics(CalcContext ctx)
    {
        // Without degrees of freedom, the function goes through all points.
        var pointCount = _y.Length;
        var degreesOfFreedom = pointCount - _usedColumns;
        var isExact = degreesOfFreedom == 0;
        var residualSquares = GetSquareSum(_target.AsSpan(_usedColumns));
        var totalSquares = GetSquareSum(_y);
        var regressionSquares = RegisterMath.Subtract(totalSquares, residualSquares);
        var determination = isExact || totalSquares == 0 ? 1 : DivideWithoutLimit(regressionSquares, totalSquares);
        var meanSquare = isExact ? 0 : DivideWithoutLimit(residualSquares, degreesOfFreedom);

        double fStatistic;
        var usedVariables = _usedColumns - (HasConstant ? 1 : 0);
        if (isExact || residualSquares == 0)
            fStatistic = double.NaN;
        else if (usedVariables == 0 || meanSquare == 0)
            fStatistic = 0;
        else
            fStatistic = Divide(DivideWithoutLimit(regressionSquares, usedVariables), meanSquare);

        var standardErrors = ctx.AllocateArray<double>(VariableCount);
        var constantStandardError = 0d;
        if (!isExact)
            constantStandardError = SetStandardErrors(ctx, standardErrors, residualSquares, degreesOfFreedom);

        return new Statistics(
            standardErrors,
            constantStandardError,
            determination,
            RegisterMath.Sqrt(meanSquare),
            fStatistic,
            degreesOfFreedom,
            regressionSquares,
            residualSquares);
    }

    /// <summary>
    /// Calculate the standard errors from the inverse of the triangular matrix.
    /// </summary>
    /// <returns>The standard error of the constant.</returns>
    private double SetStandardErrors(CalcContext ctx, double[] standardErrors, double residualSquares, int degreesOfFreedom)
    {
        // A row with 0 on the diagonal has only the number 0 in the inverse matrix.
        var size = _usedColumns;
        while (size > 0 && _diagonal[size - 1] == 0)
            --size;

        var inverse = ctx.AllocateArray<double>(Math.Max(1, size), Math.Max(1, size));
        for (var column = 0; column < size; ++column)
        {
            ctx.ThrowIfCancelled();
            if (_diagonal[column] == 0)
                continue;

            inverse[column, column] = DivideWithoutLimit(1, _diagonal[column]);
            for (var row = column - 1; row >= 0; --row)
            {
                if (_diagonal[row] == 0)
                    continue;

                var sum = 0d;
                for (var i = row + 1; i <= column; ++i)
                    sum = ToFinite(RegisterMath.Add(sum, Multiply(GetColumn(_order[i])[row], inverse[i, column])));

                inverse[row, column] = DivideWithoutLimit(-sum, _diagonal[row]);
            }
        }

        // The steps of the variables, in the order of the arguments.
        Span<int> steps = ctx.AllocateArray<int>(VariableCount);
        steps.Fill(-1);
        for (var step = 0; step < size; ++step)
        {
            if (_order[step] == VariableCount)
                continue;

            steps[_order[step]] = step;
            standardErrors[_order[step]] = RegisterMath.Sqrt(GetCovariance(step, step));
        }

        if (!HasConstant)
            return 0;

        // The constant is the mean of y without the products of the means and the coefficients. Its variance has the variances
        // of the coefficients and the covariance of each pair. A sum that is not finite is an error here.
        var variance = GetCovariance(0, 0);
        for (var i = 0; i < steps.Length; ++i)
        {
            if (steps[i] >= 0)
                variance = RegisterMath.Add(variance, Multiply(Multiply(_means[i], _means[i]), GetCovariance(steps[i], steps[i])));
        }

        for (var i = 0; i < steps.Length; ++i)
        {
            for (var j = i + 1; j < steps.Length; ++j)
            {
                ctx.ThrowIfCancelled();
                if (steps[i] >= 0 && steps[j] >= 0)
                    variance = RegisterMath.Add(variance, Multiply(Multiply(2, Multiply(_means[i], _means[j])), GetCovariance(steps[i], steps[j])));
            }
        }

        for (var i = 0; i < steps.Length; ++i)
        {
            if (steps[i] >= 0)
                variance = RegisterMath.Add(variance, Multiply(Multiply(2, -_means[i]), GetCovariance(steps[i], 0)));
        }

        return RegisterMath.Sqrt(variance);

        double GetCovariance(int row1, int row2)
        {
            // The items before the diagonal are zero.
            var sum = 0d;
            for (var column = Math.Max(row1, row2); column < size; ++column)
                sum = ToFinite(RegisterMath.Add(sum, Multiply(inverse[row1, column], inverse[row2, column])));

            return DivideWithoutLimit(Multiply(residualSquares, sum), degreesOfFreedom);
        }
    }

    private Span<double> GetColumn(int index)
    {
        return MemoryMarshal.CreateSpan(ref _columns[index, 0], _columns.GetLength(1));
    }

    private static double GetSquareSum(ReadOnlySpan<double> values)
    {
        var sum = 0d;
        foreach (var value in values)
            sum = ToFinite(RegisterMath.Add(sum, Multiply(value, value)));

        return sum;
    }

    private static double ToFinite(double value) => double.IsFinite(value) ? value : 0;

    private static double Multiply(double x, double y) => ToFinite(XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y)));

    private static double Divide(double x, double y) => ToFinite(DivideWithoutLimit(x, y));

    private static double DivideWithoutLimit(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));

    /// <summary>
    /// The statistics of a function.
    /// </summary>
    /// <param name="StandardErrors">The standard errors of the coefficients.</param>
    /// <param name="ConstantStandardError">The standard error of the constant.</param>
    /// <param name="Determination">The coefficient of determination.</param>
    /// <param name="StandardError">The standard error of the y-values.</param>
    /// <param name="FStatistic">The F statistic.</param>
    /// <param name="DegreesOfFreedom">The degrees of freedom.</param>
    /// <param name="RegressionSquares">The sum of squares that the function explains.</param>
    /// <param name="ResidualSquares">The sum of squares of the residuals.</param>
    internal readonly record struct Statistics(
        double[] StandardErrors,
        double ConstantStandardError,
        double Determination,
        double StandardError,
        double FStatistic,
        int DegreesOfFreedom,
        double RegressionSquares,
        double ResidualSquares);
}
