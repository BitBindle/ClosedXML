using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The delimiters of <c>TEXTJOIN</c>. Excel uses them one after the other, and then it starts again with the first one.
/// </summary>
internal sealed class JoinDelimiters
{
    /// <summary>
    /// The delimiters of a list that are not empty by their position. It is null if there is no such delimiter.
    /// </summary>
    private Dictionary<long, string>? _texts;

    /// <summary>
    /// The number of the delimiters in the list. It is 0 for a delimiter without a list.
    /// </summary>
    private long _count;

    private string _single = string.Empty;

    private JoinDelimiters()
    {
    }

    /// <summary>
    /// Are all delimiters empty texts?
    /// </summary>
    internal bool AreEmpty => _single.Length == 0 && _texts is null;

    /// <summary>
    /// Get the delimiter after a text.
    /// </summary>
    /// <param name="index">The position of the text. The first text has the position 0.</param>
    internal string this[long index] => _texts is null ? _single : _texts.GetValueOrDefault(index % _count, string.Empty);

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
        if (value.TryPickReference(out var reference, out _))
        {
            if (reference.IsUnion)
            {
                error = XLError.IncompatibleValue;
                return false;
            }

            foreach (var area in reference.Areas)
            {
                if (!delimiters.TryAdd(ctx, new ReferenceArray(area, ctx), out error))
                    return false;
            }

            error = default;
            return true;
        }

        return value.TryPickSingleOrMultiValue(out var single, out var array, ctx)
            ? single.ToText(ctx.Culture).TryPickT0(out delimiters._single!, out error)
            : delimiters.TryAdd(ctx, array, out error);
    }

    private bool TryAdd(CalcContext ctx, Array array, out XLError error)
    {
        // All cells after the used size are blank, and a blank cell is an empty text.
        for (var row = 0; row < array.UsedHeight; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.UsedWidth; ++column)
            {
                if (!array[row, column].ToText(ctx.Culture).TryPickT0(out var text, out error))
                    return false;

                if (text.Length > 0)
                    (_texts ??= []).Add(_count + (long)row * array.Width + column, text);
            }
        }

        _count += (long)array.Height * array.Width;
        error = default;
        return true;
    }
}
