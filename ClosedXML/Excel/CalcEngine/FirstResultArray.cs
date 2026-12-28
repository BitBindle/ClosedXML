using System;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The array of a name, of a call of a lambda or of a function such as <c>IF</c> in a normal formula. Excel adds the operator <c>@</c> to
/// such a value, if an operator, a parameter for one value or the cell uses it. So they use only the first result, e.g. in
/// <c>SUM(IF({1;0},5,7)*2)</c>. A parameter for an array uses all results, e.g. in <c>SUM(IF({1;0},5,7))</c>.
/// </summary>
internal sealed class FirstResultArray : Array
{
    private readonly Func<AnyValue>? _calculateAll;
    private readonly Func<AnyValue>? _calculateFirst;
    private AnyValue? _all;
    private AnyValue? _first;

    /// <summary>
    /// Create the array for a function before its calculation. The calculation of each result starts at its first use.
    /// </summary>
    /// <param name="calculateAll">Calculates the function with all items of its arguments.</param>
    /// <param name="calculateFirst">Calculates the function for the first item of its arguments.</param>
    internal FirstResultArray(Func<AnyValue> calculateAll, Func<AnyValue> calculateFirst)
    {
        _calculateAll = calculateAll;
        _calculateFirst = calculateFirst;
    }

    private FirstResultArray(AnyValue all)
    {
        _all = all;
    }

    public override int Width => Items.Width;

    public override int Height => Items.Height;

    public override int DistinctHeight => Items.DistinctHeight;

    public override ScalarValue this[int y, int x] => Items[y, x];

    // The engine reads HasReferences and ViewDepth before it selects the result. The values of the base class are correct, because the
    // engine reads the depth of all results again. A read of the items here would calculate the function with all items.
    private Array Items
    {
        get
        {
            var all = All;

            // The result is an error if the array has too many items.
            _ = all.TryPickScalar(out var error, out _);
            return all.TryPickArray(out var items) ? items : new ScalarArray(error, 1, 1);
        }
    }

    private AnyValue All
    {
        get
        {
            // An argument of the function can also be such an array.
            FormulaParser.EnsureSufficientStack();
            return _all ??= _calculateAll!();
        }
    }

    /// <summary>
    /// Get the value for the place that uses the result of a name, of a lambda or of a function. In a normal formula, an array becomes a
    /// <see cref="FirstResultArray"/>. The arrays with references and the arrays of a group have their own rules.
    /// </summary>
    internal static AnyValue Create(CalcContext ctx, in AnyValue value)
    {
        if (!ctx.UseImplicitIntersection || ctx.IsArrayCalculation || !ctx.HasFormulaAddress || !value.TryPickArray(out var array))
            return value;

        if (array is FirstResultArray or LambdaArray or GroupResultArray or GroupItemResults || array.HasReferences || (array.Width == 1 && array.Height == 1))
            return value;

        return new FirstResultArray(value);
    }

    /// <summary>
    /// Get all results for a parameter that accepts an array. Other values stay the same.
    /// </summary>
    internal static AnyValue ToAll(in AnyValue value)
    {
        return value.TryPickArray(out var array) && array is FirstResultArray results ? results.All : value;
    }

    /// <summary>
    /// Get the first result. A range has implicit intersection.
    /// </summary>
    internal AnyValue GetFirst()
    {
        FormulaParser.EnsureSufficientStack();
        return _first ??= _calculateFirst is null ? Items[0, 0].ToAnyValue() : _calculateFirst();
    }
}
