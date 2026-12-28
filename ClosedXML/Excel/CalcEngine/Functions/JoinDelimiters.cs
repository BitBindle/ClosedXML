using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The delimiters of <c>TEXTJOIN</c>. Excel uses them one after the other, and then it starts again with the first one.
/// </summary>
internal sealed class JoinDelimiters
{
    /// <summary>
    /// The delimiters of a list that are not empty by their position. It is null if there is no such delimiter. A long list has only
    /// the delimiters that a result can have.
    /// </summary>
    private Dictionary<long, string>? _texts;

    /// <summary>
    /// The positions of <see cref="_texts"/> from the first to the last.
    /// </summary>
    private readonly List<long> _positions = [];

    /// <summary>
    /// The number of the delimiters in the list. It is 0 for a delimiter without a list.
    /// </summary>
    private long _count;

    private string _single = string.Empty;

    private JoinDelimiters()
    {
    }

    /// <summary>
    /// Get the delimiter after a text.
    /// </summary>
    /// <param name="index">The position of the text. The first text has the position 0.</param>
    internal string this[long index] => _texts is null ? _single : _texts.GetValueOrDefault(index % _count, string.Empty);

    /// <summary>
    /// Get the position of the first text at or after the <paramref name="index"/> with a delimiter that is not empty. The result is
    /// <see cref="long.MaxValue"/> if all delimiters are empty.
    /// </summary>
    internal long GetNextIndex(long index)
    {
        if (_texts is null)
            return _single.Length == 0 ? long.MaxValue : index;

        var position = index % _count;
        var next = _positions.BinarySearch(position);
        if (next < 0)
            next = ~next;

        return index - position + (next < _positions.Count ? _positions[next] : _count + _positions[0]);
    }

    /// <summary>
    /// Get the delimiters from an argument.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="value">A text, an array of texts or a reference. A reference to more than one sheet has the texts of each sheet.</param>
    /// <param name="delimiters">The delimiters.</param>
    /// <param name="error">The first error of the argument.</param>
    internal static bool TryCreate(CalcContext ctx, in AnyValue value, out JoinDelimiters delimiters, out XLError error)
    {
        delimiters = new JoinDelimiters();
        if (value.TryPickReference(out var reference, out _) && !reference.IsSingleCell())
        {
            if (reference.IsUnion)
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            foreach (var area in reference.Areas)
            {
                if (!delimiters.TryAdd(ctx, area, out error))
                    return false;
            }

            error = default;
            return true;
        }

        return value.TryPickSingleOrMultiValue(out var single, out var array, ctx)
            ? single.ToText(ctx.Culture).TryPickT0(out delimiters._single!, out error)
            : delimiters.TryAdd(ctx, array, out error);
    }

    private bool TryAdd(CalcContext ctx, XLRangeAddress address, out XLError error)
    {
        var sheet = address.Worksheet ?? ctx.Worksheet;
        var area = Area.FromRangeAddress(address);

        // The other cells are blank, and a blank cell is an empty text.
        var cells = ctx.GetUsedCells(sheet, area);
        while (cells.MoveNext())
        {
            ctx.ThrowIfCancelled();
            var point = cells.Current;
            var position = (long)(point.Row - area.TopRow) * area.Width + point.Column - area.LeftColumn;
            if (!TryAdd(ctx, ctx.GetCellValue(sheet, point.Row, point.Column), position, out error))
                return false;
        }

        _count += (long)area.Height * area.Width;
        error = default;
        return true;
    }

    private bool TryAdd(CalcContext ctx, Array array, out XLError error)
    {
        // The array can be a view of a full sheet. The items after the used size are blank, and a blank item is an empty text.
        for (var row = 0; row < array.UsedHeight; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.UsedWidth; ++column)
            {
                if (!TryAdd(ctx, array[row, column], (long)row * array.Width + column, out error))
                    return false;
            }
        }

        _count = (long)array.Height * array.Width;
        error = default;
        return true;
    }

    private bool TryAdd(CalcContext ctx, ScalarValue value, long position, out XLError error)
    {
        if (!value.ToText(ctx.Culture).TryPickT0(out var text, out error))
            return false;

        // Each of these texts adds at least one character, so the result is too long before it needs a text after them.
        const int maxTexts = XLHelper.CellTextLimit + 1;
        if (text.Length > 0 && _positions.Count < maxTexts)
        {
            (_texts ??= []).Add(_count + position, text);
            _positions.Add(_count + position);
        }

        return true;
    }
}
