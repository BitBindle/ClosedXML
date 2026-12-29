using System.Collections.Generic;
using ClosedXML.Excel.CalcEngine.Exceptions;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// An array that has arrays as items, e.g. the result of <c>GROUPBY</c> with a function that returns an array. A cell and an operator
/// of an array formula read such an item as <c>#VALUE!</c>. <c>INDEX</c> and the functions that move items return the complete item. An
/// item can also be a lambda, e.g. in <c>HSTACK(SUM,MAX)</c>.
/// </summary>
internal sealed class NestedArray(AnyValue[,] items) : Array
{
    public override int Width => items.GetLength(1);

    public override int Height => items.GetLength(0);

    public override bool HasReferences => true;

    public override ScalarValue this[int y, int x] => GetValue(items[y, x]);

    public override AnyValue GetItem(int y, int x) => items[y, x];

    /// <summary>
    /// Get the value that a cell shows for an item.
    /// </summary>
    public static ScalarValue GetValue(in AnyValue item)
    {
        if (item.TryPickScalar(out var value, out _))
            return value;

        return item.IsLambda ? XLError.Calculation : XLError.IncompatibleValue;
    }

    /// <summary>
    /// Is an item an array or a lambda?
    /// </summary>
    public static bool ContainsArray(Array array, CalcContext ctx)
    {
        if (!array.HasReferences)
            return false;

        for (var row = 0; row < array.Height; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.Width; ++column)
            {
                if (array.GetItem(row, column).TryPickArray(out _))
                    return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Replace each array with its first value. The references and the lambdas stay in the array.
    /// </summary>
    public static NestedArray ReadFirstValues(Array array, CalcContext ctx) => Replace(array, null, ctx);

    /// <summary>
    /// Is an item a lambda? An array of references has no lambda, also if all its references are errors.
    /// </summary>
    public static bool ContainsLambda(Array array, CalcContext ctx)
    {
        if (!array.HasReferences)
            return false;

        for (var row = 0; row < array.Height; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.Width; ++column)
            {
                if (array.GetItem(row, column).IsLambda)
                    return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Replace each lambda with its error value. The references and the arrays stay in the array.
    /// </summary>
    public static Array ReadLambdas(Array array, CalcContext ctx)
    {
        if (!ContainsLambda(array, ctx))
            return array;

        var result = ctx.AllocateArray<AnyValue>(array.Height, array.Width);
        for (var row = 0; row < array.Height; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.Width; ++column)
            {
                var item = array.GetItem(row, column);
                result[row, column] = item.IsLambda ? XLError.Calculation : item;
            }
        }

        return new NestedArray(result);
    }

    /// <summary>
    /// Replace each array with a value. The references stay in the array.
    /// </summary>
    public static NestedArray Replace(Array array, ScalarValue? value, CalcContext ctx)
    {
        var result = ctx.AllocateArray<AnyValue>(array.Height, array.Width);
        for (var row = 0; row < array.Height; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.Width; ++column)
            {
                var item = array.GetItem(row, column);
                result[row, column] = item.TryPickArray(out _) && value is not null ? value.Value.ToAnyValue() : GetFirstValue(item);
            }
        }

        return new NestedArray(result);
    }

    /// <summary>
    /// Replace the first array and all items after it with blank values. The references stay in the array.
    /// </summary>
    public static NestedArray ReadValuesBeforeArray(Array array, CalcContext ctx)
    {
        var result = ctx.AllocateArray<AnyValue>(array.Height, array.Width);
        for (var row = 0; row < array.Height; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.Width; ++column)
            {
                var item = array.GetItem(row, column);
                if (item.TryPickArray(out _))
                    return new NestedArray(result);

                result[row, column] = item;
            }
        }

        return new NestedArray(result);
    }

    /// <summary>
    /// Get the first value of an array. If this value is also an array, get the first value of that array. Other values stay the same, also
    /// a lambda.
    /// </summary>
    public static AnyValue GetFirstValue(AnyValue value)
    {
        while (value.TryPickArray(out var array) && array is not LambdaArray)
            value = array.GetItem(0, 0);

        return value;
    }

    /// <summary>
    /// Get one row with the values of the array and of all its arrays. The references stay in the row.
    /// </summary>
    /// <exception cref="ArrayTooLargeException">The arrays have too many values.</exception>
    public static NestedArray ReadAllValues(Array array, CalcContext ctx)
    {
        // An item can be in the array many times, so the number of values has no relation to the used memory.
        var count = 0;
        foreach (var _ in GetAllValues(array, ctx))
        {
            if (++count > MaxItems)
                throw new ArrayTooLargeException();
        }

        var result = ctx.AllocateArray<AnyValue>(1, count);
        var column = 0;
        foreach (var value in GetAllValues(array, ctx))
            result[0, column++] = value;

        return new NestedArray(result);
    }

    private static IEnumerable<AnyValue> GetAllValues(Array array, CalcContext ctx)
    {
        // Each array can have a different array, so a recursion can need too much of the stack.
        var parents = new Stack<(Array Array, int Row, int Column)>();
        var (row, column) = (0, 0);
        while (true)
        {
            if (column == array.Width)
            {
                ctx.ThrowIfCancelled();
                (row, column) = (row + 1, 0);
            }

            if (row == array.Height)
            {
                if (!parents.TryPop(out var parent))
                    yield break;

                (array, row, column) = parent;
                continue;
            }

            var item = array.GetItem(row, column++);
            if (item.TryPickArray(out var nested) && nested is not LambdaArray)
            {
                parents.Push((array, row, column));
                (array, row, column) = (nested, 0, 0);
                continue;
            }

            yield return item;
        }
    }
}
