using System;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The result of <c>OFFSET</c> or <c>INDIRECT</c> for an array in an argument of one value. Each item is a reference or an
/// error, e.g. <c>OFFSET(A1,{0;1},0,3)</c> has the items <c>A1:A3</c> and <c>A2:A4</c>.
/// </summary>
/// <remarks>
/// Only a few functions read the references. The value of an item is <c>#VALUE!</c> for all other functions and operators.
/// </remarks>
internal sealed class ReferencesArray : Array
{
    private readonly AnyValue[,] _items;

    public ReferencesArray(AnyValue[,] items)
    {
        _items = items;
    }

    /// <summary>
    /// The only item that a normal formula uses in most functions and operators.
    /// </summary>
    public AnyValue First => _items[0, 0];

    public override int Width => _items.GetLength(1);

    public override int Height => _items.GetLength(0);

    public override ScalarValue this[int y, int x] => _items[y, x].TryPickScalar(out var value, out _) ? value : XLError.IncompatibleValue;

    /// <summary>
    /// Get the first item of an array of references in a normal formula. Other values stay the same.
    /// </summary>
    public static AnyValue ToFirstInNormalFormula(in AnyValue value, CalcContext ctx)
    {
        return !ctx.IsArrayFormula && value.TryPickArray(out var array) && array is ReferencesArray references ? references.First : value;
    }

    /// <summary>
    /// Get the item for a call of a function. As in <see cref="Array.Broadcast"/>, one row or one column is enough for all
    /// calls.
    /// </summary>
    public AnyValue GetItem(int row, int column)
    {
        var y = Height == 1 ? 0 : row;
        var x = Width == 1 ? 0 : column;
        return y < Height && x < Width ? _items[y, x] : XLError.NoValueAvailable;
    }

    /// <summary>
    /// Get the array that a function reads, if it does not calculate a result for each reference.
    /// </summary>
    public Array Read(ReferenceItems kind, CalcContext ctx)
    {
        ScalarValue? value = kind switch
        {
            ReferenceItems.FirstCell => null,
            ReferenceItems.Text => string.Empty,
            ReferenceItems.NumberError => XLError.NumberInvalid,
            ReferenceItems.NotAvailableError => XLError.NoValueAvailable,
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };

        var values = ctx.AllocateArray<ScalarValue>(Height, Width);
        for (var y = 0; y < Height; ++y)
        {
            ctx.ThrowIfCancelled();
            for (var x = 0; x < Width; ++x)
            {
                values[y, x] = _items[y, x].TryPickReference(out var reference, out _)
                    ? value ?? GetFirstCell(reference, ctx)
                    : this[y, x];
            }
        }

        return new ConstArray(values);
    }

    private static ScalarValue GetFirstCell(Reference reference, CalcContext ctx)
    {
        var area = reference.Areas[0];
        return ctx.GetCellValue(area.Worksheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber);
    }
}
