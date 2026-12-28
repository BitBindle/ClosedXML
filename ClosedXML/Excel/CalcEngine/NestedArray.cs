namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// An array that has arrays as items, e.g. the result of <c>GROUPBY</c> with a function that returns an array. A cell and most
/// functions read such an item as <c>#VALUE!</c>. <c>INDEX</c> and the functions that move items return the complete item.
/// </summary>
internal sealed class NestedArray(AnyValue[,] items) : Array
{
    public override int Width => items.GetLength(1);

    public override int Height => items.GetLength(0);

    public override bool HasReferences => true;

    public override ScalarValue this[int y, int x] => items[y, x].TryPickScalar(out var value, out _) ? value : XLError.IncompatibleValue;

    public override AnyValue GetItem(int y, int x) => items[y, x];
}
