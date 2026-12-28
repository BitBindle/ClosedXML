namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The results of <c>N</c> or <c>T</c> for the values of a <see cref="GroupResultArray"/>. Other functions read all values. As the result
/// of the formula, Excel shows <c>#VALUE!</c>, e.g. for <c>N(INDEX(GROUPBY({"a";"b"},{1;2},LAMBDA(x,{3,4}),0,0),1,2))</c>.
/// </summary>
internal sealed class GroupItemResults(Array original) : ArrayView(original)
{
    /// <summary>
    /// Get the result of <c>N</c> or <c>T</c> for an argument with more than one value.
    /// </summary>
    public static AnyValue Create(CalcContext ctx, Array argument, AnyValue results)
    {
        // An array formula shows all results. It is a formula with an operator or a function that has a result for each item.
        return argument is GroupResultArray && !ctx.HasArrayOperation && results.TryPickArray(out var array) ? new GroupItemResults(array) : results;
    }
}
