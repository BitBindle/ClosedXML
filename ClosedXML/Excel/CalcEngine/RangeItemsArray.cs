using System;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The items that <c>CHOOSE</c> takes from ranges in a normal formula, because its index is an array. A parameter for an array uses these
/// items, e.g. in <c>VLOOKUP("a",CHOOSE({1,2},B1:B3,A1:A3),2,FALSE)</c>. An operator, a parameter for one value and the cell need one
/// value of each range. So Excel uses implicit intersection for the ranges, e.g. in <c>CHOOSE({1;1},Z1:Z2)&amp;"|"</c>. The
/// calculation of each result starts at its first use. But a <c>CHOOSE</c> in a different <c>CHOOSE</c> calculates its two results
/// immediately.
/// </summary>
/// <param name="calculateItems">Calculates the function with all items of the ranges.</param>
/// <param name="calculateIntersected">Calculates the function with one cell for each range.</param>
internal sealed class RangeItemsArray(Func<AnyValue> calculateItems, Func<AnyValue> calculateIntersected) : Array
{
    private AnyValue? _result;
    private AnyValue? _intersected;

    public override int Width => Items.Width;

    public override int Height => Items.Height;

    public override int DistinctHeight => Items.DistinctHeight;

    public override ScalarValue this[int y, int x] => Items[y, x];

    // The engine reads HasReferences and ViewDepth before it selects the result. The values of the base class are correct, because the
    // items are values in a new array. A read of the items here would calculate the function with all items.
    private Array Items
    {
        get
        {
            var result = Result;

            // The result is an error if the array has too many items.
            _ = result.TryPickScalar(out var error, out _);
            return result.TryPickArray(out var items) ? items : new ScalarArray(error, 1, 1);
        }
    }

    private AnyValue Result => _result ??= calculateItems();

    /// <summary>
    /// Get the result with all items for a parameter that accepts an array. Other values stay the same.
    /// </summary>
    internal static AnyValue ToItems(in AnyValue value)
    {
        return value.TryPickArray(out var array) && array is RangeItemsArray rangeItems ? rangeItems.Result : value;
    }

    /// <summary>
    /// Get the result of the function for the ranges after the implicit intersection.
    /// </summary>
    internal AnyValue GetIntersected() => _intersected ??= calculateIntersected();
}
