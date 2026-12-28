namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The results of a function for the values of a <see cref="GroupResultArray"/>. Only <c>N</c>, <c>T</c>, <c>ISEVEN</c>, <c>ISODD</c> and
/// the functions of the former Analysis ToolPak have this result. The functions and the operators that use it also have it. Other
/// functions, e.g. <c>SUM</c>, read all values. As the result of a dynamic array formula, Excel shows <c>#VALUE!</c>, e.g. for
/// <c>N(INDEX(GROUPBY({"a";"b"},{1;2},LAMBDA(x,{3,4}),0,0),1,2))</c>.
/// </summary>
internal sealed class GroupItemResults(Array original, bool showsFirstValue = false) : ArrayView(original)
{
    /// <summary>
    /// Does a dynamic array formula show the first value and not the error? <c>IF</c>, <c>CHOOSE</c> and <c>LET</c> cause this.
    /// </summary>
    public bool ShowsFirstValue => showsFirstValue;

    /// <summary>
    /// Get the result of a function that calculates each item of its argument.
    /// </summary>
    public static AnyValue Create(CalcContext ctx, Array argument, AnyValue results)
    {
        // An array formula shows all results. It is a formula with an operator or a function that has a result for each item.
        var isGroup = argument is GroupResultArray or GroupItemResults;
        return isGroup && !ctx.HasArrayOperation && results.TryPickArray(out var array) ? new GroupItemResults(array) : results;
    }

    /// <summary>
    /// Get the result of an operator or a function with these operands.
    /// </summary>
    public static AnyValue Create(CalcContext ctx, Array? left, Array? right, AnyValue results)
    {
        if (left is not (null or GroupResultArray or GroupItemResults) || right is not (null or GroupResultArray or GroupItemResults))
            ctx.HasArrayOperation = true;

        return left is GroupItemResults || right is GroupItemResults ? Create(ctx, (left as GroupItemResults ?? right)!, results) : results;
    }

    /// <summary>
    /// Change the results to the value that a function or <c>LET</c> returns, if it selects one of its arguments.
    /// </summary>
    /// <param name="name">The name of the function.</param>
    /// <param name="result">The result of the function.</param>
    public static AnyValue Select(string name, AnyValue result)
    {
        if (!result.TryPickArray(out var array) || array is not GroupItemResults items)
            return result;

        if (IsName("IF") || IsName("CHOOSE") || IsName("LET"))
            return new GroupItemResults(items.Original, showsFirstValue: true);

        return IsName("SWITCH") || IsName("IFS") ? items.Original : result;

        bool IsName(string other) => XLHelper.FunctionComparer.Equals(name, other);
    }

    /// <summary>
    /// Get the value that the cell of a dynamic array formula shows.
    /// </summary>
    public static AnyValue ToFormulaResult(AnyValue result)
    {
        if (!result.TryPickArray(out var array) || array is not GroupItemResults items)
            return result;

        return items.ShowsFirstValue ? items[0, 0].ToAnyValue() : XLError.IncompatibleValue;
    }
}
