using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The LU factorization of a square matrix with the rounding of Excel. <c>MDETERM</c> and <c>MINVERSE</c> use it.
/// </summary>
/// <remarks>
/// The factorization is that of Doolittle with a search for the largest pivot in the column. A product and a quotient that are
/// less than the smallest normal number are zero. A sum and a difference keep such a value.
/// </remarks>
internal readonly ref struct MatrixFactorization
{
    private readonly CalcContext _ctx;

    // The multipliers are below the diagonal. The upper factor is on the diagonal and above it.
    private readonly double[,] _factors;

    // The index of the row of the original matrix for each row of the factors. It is empty for a determinant.
    private readonly int[] _rows;

    private MatrixFactorization(double[,] factors, int[] rows, CalcContext ctx)
    {
        _factors = factors;
        _rows = rows;
        _ctx = ctx;
    }

    /// <summary>
    /// Get the determinant. The result is not finite, if a value of the calculation is out of the range of a double.
    /// </summary>
    /// <param name="matrix">A square matrix. The method overwrites it.</param>
    /// <param name="ctx">The context of the calculation.</param>
    internal static double GetDeterminant(double[,] matrix, CalcContext ctx)
    {
        var size = matrix.GetLength(0);
        var factorization = new MatrixFactorization(matrix, [], ctx);

        var determinant = 1d;
        for (var step = 0; step < size; ++step)
        {
            if (factorization.MovePivot(step))
                determinant = -determinant;

            var pivot = matrix[step, step];

            // Excel does not change the only item of a matrix, also if it is less than the smallest normal number.
            determinant = step == 0 ? determinant * pivot : Multiply(determinant, pivot);
            if (pivot == 0 && double.IsFinite(determinant))
                return 0;

            if (!double.IsFinite(determinant) || !factorization.TryEliminate(step))
                return double.NaN;
        }

        // The sum changes a negative zero to zero.
        return determinant + 0.0;
    }

    /// <summary>
    /// Get the inverse matrix.
    /// </summary>
    /// <param name="matrix">A square matrix. The method overwrites it.</param>
    /// <param name="ctx">The context of the calculation.</param>
    /// <returns><c>null</c> if the matrix has no inverse, or if a value of the calculation is out of the range of a double.</returns>
    internal static double[,]? GetInverse(double[,] matrix, CalcContext ctx)
    {
        var size = matrix.GetLength(0);
        var rows = ctx.AllocateArray<int>(size);
        for (var row = 0; row < size; ++row)
            rows[row] = row;

        var factorization = new MatrixFactorization(matrix, rows, ctx);
        for (var step = 0; step < size; ++step)
        {
            factorization.MovePivot(step);
            if (XLMath.ToZeroIfSubnormal(matrix[step, step]) == 0 || !factorization.TryEliminate(step))
                return null;
        }

        var inverse = ctx.AllocateArray<double>(size, size);
        for (var column = 0; column < size; ++column)
        {
            if (!factorization.TrySolve(inverse, column))
                return null;
        }

        return inverse;
    }

    /// <summary>
    /// The product with the rounding of Excel. A product that is less than the smallest normal number is zero.
    /// </summary>
    internal static double Multiply(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

    private static double Divide(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));

    /// <summary>
    /// Move the row with the largest item of the column to the row of the step.
    /// </summary>
    /// <returns><c>true</c> if the method exchanged two rows.</returns>
    private bool MovePivot(int step)
    {
        var size = _factors.GetLength(0);
        var pivotRow = step;
        var pivot = Math.Abs(_factors[step, step]);
        for (var row = step + 1; row < size; ++row)
        {
            // Excel ignores a very small difference.
            var candidate = Math.Abs(_factors[row, step]);
            if (candidate > pivot && !XLMath.IsZeroAsLogical(RegisterMath.Subtract(candidate, pivot)))
            {
                pivot = candidate;
                pivotRow = row;
            }
        }

        if (pivotRow == step)
            return false;

        for (var column = 0; column < size; ++column)
            (_factors[step, column], _factors[pivotRow, column]) = (_factors[pivotRow, column], _factors[step, column]);

        if (_rows.Length > 0)
            (_rows[step], _rows[pivotRow]) = (_rows[pivotRow], _rows[step]);

        return true;
    }

    /// <summary>
    /// Change the items below the pivot to zero, and keep the multipliers there.
    /// </summary>
    private bool TryEliminate(int step)
    {
        var size = _factors.GetLength(0);
        var pivot = _factors[step, step];
        for (var row = step + 1; row < size; ++row)
        {
            _ctx.ThrowIfCancelled();
            if (XLMath.IsZeroAsLogical(_factors[row, step]))
            {
                _factors[row, step] = 0;
                continue;
            }

            if (double.IsSubnormal(pivot))
                return false;

            var multiplier = Divide(_factors[row, step], pivot);
            _factors[row, step] = multiplier;
            for (var column = step + 1; column < size; ++column)
            {
                var difference = RegisterMath.Subtract(_factors[row, column], Multiply(multiplier, _factors[step, column]));
                if (!double.IsFinite(difference))
                    return false;

                _factors[row, column] = difference;
            }
        }

        return true;
    }

    /// <summary>
    /// Calculate one column of the inverse matrix.
    /// </summary>
    private bool TrySolve(double[,] inverse, int column)
    {
        var size = _rows.Length;
        for (var row = 0; row < size; ++row)
        {
            _ctx.ThrowIfCancelled();
            double value = _rows[row] == column ? 1 : 0;
            for (var i = 0; i < row; ++i)
                value = RegisterMath.Subtract(value, Multiply(_factors[row, i], inverse[i, column]));

            if (!double.IsFinite(value))
                return false;

            inverse[row, column] = value;
        }

        for (var row = size - 1; row >= 0; --row)
        {
            _ctx.ThrowIfCancelled();
            var value = inverse[row, column];
            for (var i = row + 1; i < size; ++i)
                value = RegisterMath.Subtract(value, Multiply(_factors[row, i], inverse[i, column]));

            // The sum changes a negative zero to zero.
            value = Divide(value, _factors[row, row]) + 0.0;
            if (!double.IsFinite(value))
                return false;

            inverse[row, column] = value;
        }

        return true;
    }
}
