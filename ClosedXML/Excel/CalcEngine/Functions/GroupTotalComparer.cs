using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// Compares the totals that sort the groups of <c>GROUPBY</c> and <c>PIVOTBY</c>. The order is: numbers, texts, logical values, arrays,
/// references, errors, blank values. The order is a recorded result of Excel in the repository DnaCalc/DnaCalc.
/// </summary>
internal sealed class GroupTotalComparer(CalcContext ctx)
{
    private readonly ScalarValueComparer _comparer = ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture);

    public int Compare(AnyValue x, AnyValue y)
    {
        if (x.TryPickArray(out var left) && y.TryPickArray(out var right))
            return CompareArrays(left, right);

        return CompareItems(x, y);
    }

    /// <summary>
    /// Compare the items of the rows, one row after the other. An array that has the first items of the other array is before it.
    /// </summary>
    private int CompareArrays(Array x, Array y)
    {
        for (var row = 0; row < Math.Min(x.Height, y.Height); ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < Math.Min(x.Width, y.Width); ++column)
            {
                var result = CompareItems(x.GetItem(row, column), y.GetItem(row, column));
                if (result != 0)
                    return result;
            }

            if (x.Width != y.Width)
                return x.Width.CompareTo(y.Width);
        }

        return x.Height.CompareTo(y.Height);
    }

    /// <summary>
    /// Compare two values. Two references are equal. Two arrays in arrays are also equal, because their order is not recorded.
    /// </summary>
    private int CompareItems(AnyValue x, AnyValue y)
    {
        ctx.ThrowIfCancelled();
        var isLeftScalar = x.TryPickScalar(out var left, out _);
        var isRightScalar = y.TryPickScalar(out var right, out _);
        return isLeftScalar && isRightScalar ? _comparer.Compare(left, right) : GetPosition(x).CompareTo(GetPosition(y));
    }

    private static int GetPosition(AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
            return scalar.IsError || scalar.IsBlank ? 3 : 0;

        return collection.TryPickT0(out _, out _) ? 1 : 2;
    }
}
