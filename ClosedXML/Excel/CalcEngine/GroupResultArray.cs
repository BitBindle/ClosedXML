namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The array that a function of <c>GROUPBY</c> or <c>PIVOTBY</c> returns for a group. In a normal formula, it has implicit intersection
/// as a reference, but the result is always its first value. The calculated results of this array do not have this rule.
/// </summary>
internal sealed class GroupResultArray(Array original) : Array
{
    public override int Width => original.Width;

    public override int Height => original.Height;

    public override int UsedWidth => original.UsedWidth;

    public override int UsedHeight => original.UsedHeight;

    public override int DistinctHeight => original.DistinctHeight;

    public override int ViewDepth { get; } = original.ViewDepth + 1;

    public override bool HasReferences => original.HasReferences;

    public override ScalarValue this[int y, int x] => original[y, x];

    public override AnyValue GetItem(int y, int x) => original.GetItem(y, x);
}
