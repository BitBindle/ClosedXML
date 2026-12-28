namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// An array with the values of a different array. The type of the view has a rule for the use of the values.
/// </summary>
internal abstract class ArrayView(Array original) : Array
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

    /// <summary>
    /// Get the array without the rule of the view. Other values stay the same.
    /// </summary>
    public static AnyValue ToOriginal(in AnyValue value)
    {
        return value.TryPickArray(out var array) && array is ArrayView view ? view.Original : value;
    }

    protected Array Original => original;
}
