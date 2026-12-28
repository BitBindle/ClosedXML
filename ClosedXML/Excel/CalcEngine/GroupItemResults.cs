namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The results of a function for the values of a <see cref="GroupResultArray"/>. Only <c>N</c>, <c>T</c>, <c>ISEVEN</c>, <c>ISODD</c> and
/// the functions of the former Analysis ToolPak have this result. The functions and the operators that use it also have it. Other
/// functions, e.g. <c>SUM</c>, read all values. As the result of a dynamic array formula, Excel shows <c>#VALUE!</c>, e.g. for
/// <c>N(INDEX(GROUPBY({"a";"b"},{1;2},LAMBDA(x,{3,4}),0,0),1,2))</c>.
/// </summary>
internal sealed class GroupItemResults(Array original) : ArrayView(original)
{
    /// <summary>
    /// Get the result of a function that calculates each item of its argument.
    /// </summary>
    public static AnyValue Create(CalcContext ctx, Array argument, AnyValue results)
    {
        // An array formula and a LAMBDA use all results. An array formula has an operator or a function with a result for each item.
        var isGroup = argument is GroupResultArray or GroupItemResults;
        return isGroup && ctx.HasGroupItemResults && results.TryPickArray(out var array) ? new GroupItemResults(array) : results;
    }

    /// <summary>
    /// Get the result of an operator with these operands.
    /// </summary>
    public static AnyValue Create(CalcContext ctx, Array? left, Array? right, AnyValue results)
    {
        if (left is not (null or GroupResultArray or GroupItemResults) || right is not (null or GroupResultArray or GroupItemResults))
            ctx.HasArrayOperation = true;

        return left is GroupItemResults || right is GroupItemResults ? Create(ctx, (left as GroupItemResults ?? right)!, results) : results;
    }

    /// <summary>
    /// Get the first value of the results. Other values stay the same.
    /// </summary>
    public static AnyValue ToFirstValue(in AnyValue value)
    {
        return value.TryPickArray(out var array) && array is GroupItemResults ? array[0, 0].ToAnyValue() : value;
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
            return new GroupResultArray(items.Original, showsFirstValue: true);

        return IsName("SWITCH") || IsName("IFS") ? items.Original : result;

        bool IsName(string other) => XLHelper.FunctionComparer.Equals(name, other);
    }

    /// <summary>
    /// Get the value that the cell of a dynamic array formula shows.
    /// </summary>
    public static AnyValue ToFormulaResult(AnyValue result)
    {
        if (!result.TryPickArray(out var array))
            return result;

        return array switch
        {
            GroupItemResults => XLError.IncompatibleValue,
            GroupResultArray { ShowsFirstValue: true } => array[0, 0].ToAnyValue(),
            _ => result,
        };
    }
}
