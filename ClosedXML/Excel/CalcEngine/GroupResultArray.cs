namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The array that a function of <c>GROUPBY</c> or <c>PIVOTBY</c> returns for a group. In a normal formula, it has implicit intersection
/// as a reference, but the result is always its first value. The calculated results of this array do not have this rule.
/// </summary>
internal sealed class GroupResultArray(Array original, bool showsFirstValue = false) : ArrayView(original)
{
    /// <summary>
    /// Do a dynamic array formula and its operators also use only the first value? This is the case for the <see cref="GroupItemResults"/>
    /// that <c>IF</c>, <c>CHOOSE</c> or <c>LET</c> returns.
    /// </summary>
    public bool ShowsFirstValue => showsFirstValue;

    /// <summary>
    /// Get the first value of the array of a group. Other values stay the same.
    /// </summary>
    public static AnyValue ToFirstValue(in AnyValue value)
    {
        return value.TryPickArray(out var array) && array is GroupResultArray ? NestedArray.GetFirstValue(array) : value;
    }

    /// <summary>
    /// Get some rows and columns of the array of a group. They have the same rule as the array.
    /// </summary>
    public static AnyValue Select(Array array, Array selected)
    {
        return array is GroupResultArray group ? new GroupResultArray(selected, group.ShowsFirstValue) : selected;
    }
}
