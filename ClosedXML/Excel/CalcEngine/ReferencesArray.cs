using System;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The result of <c>OFFSET</c> or <c>INDIRECT</c> for an array in an argument of one value. Each item is a reference or an
/// error, e.g. <c>OFFSET(A1,{0;1},0,3)</c> has the items <c>A1:A3</c> and <c>A2:A4</c>.
/// </summary>
/// <remarks>
/// The functions that move items, e.g. <c>VSTACK</c>, keep the references in their result. Only a few other functions read the
/// references. The value of an item is <c>#VALUE!</c> for all other functions and operators.
/// </remarks>
internal sealed class ReferencesArray : Array
{
    private readonly AnyValue[,] _items;

    public ReferencesArray(AnyValue[,] items)
    {
        _items = items;
    }

    public override int Width => _items.GetLength(1);

    public override int Height => _items.GetLength(0);

    public override ScalarValue this[int y, int x] => _items[y, x].TryPickScalar(out var value, out _) ? value : XLError.IncompatibleValue;

    public override bool HasReferences => true;

    public override AnyValue GetItem(int y, int x) => _items[y, x];

    /// <summary>
    /// Get the first item of an array of references in a normal formula. It is the only item that a normal formula uses in most
    /// functions and operators. Other values stay the same.
    /// </summary>
    public static AnyValue ToFirstInNormalFormula(in AnyValue value, CalcContext ctx)
    {
        return !ctx.IsArrayFormula && value.TryPickArray(out var array) && array is ReferencesArray references ? references.GetItem(0, 0) : value;
    }

    /// <summary>
    /// Get the item for a call of a function. As in <see cref="Array.Broadcast"/>, one row or one column is enough for all
    /// calls.
    /// </summary>
    public static AnyValue GetItemOfCall(Array array, int row, int column)
    {
        var y = array.Height == 1 ? 0 : row;
        var x = array.Width == 1 ? 0 : column;
        return y < array.Height && x < array.Width ? array.GetItem(y, x) : XLError.NoValueAvailable;
    }

    /// <summary>
    /// Get the array that a function reads, if it does not calculate a result for each reference. Only the references change.
    /// </summary>
    public static Array Read(Array array, ReferenceItems kind, CalcContext ctx)
    {
        ScalarValue? value = kind switch
        {
            ReferenceItems.FirstCell or ReferenceItems.OneCell => null,
            ReferenceItems.Text => string.Empty,
            ReferenceItems.NumberError => XLError.NumberInvalid,
            ReferenceItems.NotAvailableError => XLError.NoValueAvailable,
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };

        var values = ctx.AllocateArray<ScalarValue>(array.Height, array.Width);
        for (var y = 0; y < array.Height; ++y)
        {
            ctx.ThrowIfCancelled();
            for (var x = 0; x < array.Width; ++x)
            {
                if (!array.GetItem(y, x).TryPickReference(out var reference, out _))
                    values[y, x] = array[y, x];
                else if (kind == ReferenceItems.OneCell && !reference.IsSingleCell())
                    values[y, x] = XLError.IncompatibleValue;
                else
                    values[y, x] = value ?? GetFirstCell(reference, ctx);
            }
        }

        return new ConstArray(values);
    }

    /// <summary>
    /// Get the value of an item. The value of a reference is its first cell.
    /// </summary>
    public static ScalarValue GetValueOrFirstCell(Array array, int row, int column, CalcContext ctx)
    {
        return array.HasReferences && array.GetItem(row, column).TryPickReference(out var reference, out _) ? GetFirstCell(reference, ctx) : array[row, column];
    }

    private static ScalarValue GetFirstCell(Reference reference, CalcContext ctx)
    {
        var area = reference.Areas[0];
        return ctx.GetCellValue(area.Worksheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber);
    }
}
