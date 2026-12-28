namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The array that a function of <c>GROUPBY</c> or <c>PIVOTBY</c> returns for a group. In a normal formula, it has implicit intersection
/// as a reference, but the result is always its first value. The calculated results of this array do not have this rule.
/// </summary>
internal sealed class GroupResultArray(Array original) : ArrayView(original)
{
    /// <summary>
    /// Get the first value of the array of a group. Other values stay the same.
    /// </summary>
    public static AnyValue ToFirstValue(in AnyValue value)
    {
        return value.TryPickArray(out var array) && array is GroupResultArray ? NestedArray.GetFirstValue(array) : value;
    }
}
