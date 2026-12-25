using System;
using System.Buffers;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The delimiters of <c>TEXTBEFORE</c>, <c>TEXTAFTER</c> and <c>TEXTSPLIT</c>. If several delimiters are at the same
/// position, the longest one is the delimiter.
/// </summary>
internal sealed class TextDelimiters
{
    private readonly HashSet<string>.AlternateLookup<ReadOnlySpan<char>> _delimiters;
    private readonly int[] _lengths;
    private readonly SearchValues<char> _firstCharacters;
    private readonly bool _ignoresCase;
    private readonly bool _isReversed;

    private TextDelimiters(HashSet<string> delimiters, bool hasEmpty, bool ignoresCase, bool isReversed)
    {
        HasEmpty = hasEmpty;
        _delimiters = delimiters.GetAlternateLookup<ReadOnlySpan<char>>();
        _lengths = [.. delimiters.Select(static x => x.Length).Distinct().OrderDescending()];

        // The search values for texts need too much memory for a column of delimiters.
        _firstCharacters = SearchValues.Create([.. delimiters.Select(static x => x[0]).Distinct()]);
        _ignoresCase = ignoresCase;
        _isReversed = isReversed;
    }

    /// <summary>
    /// Is one of the delimiters an empty text? A blank cell is also an empty text.
    /// </summary>
    internal bool HasEmpty { get; }

    /// <summary>
    /// Get the delimiters from an argument.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="value">A text or an array of texts.</param>
    /// <param name="ignoresCase">Does the case of the letters not matter?</param>
    /// <param name="isReversed">Does the search start at the end of the text?</param>
    /// <param name="delimiters">The delimiters.</param>
    /// <param name="error">The error of the argument.</param>
    internal static bool TryCreate(CalcContext ctx, in AnyValue value, bool ignoresCase, bool isReversed, out TextDelimiters delimiters, out XLError error)
    {
        delimiters = null!;
        if (!DynamicArrays.TryGetArray(value, ctx, out var array, out error))
            return false;

        var texts = new HashSet<string>(StringComparer.Ordinal);

        // All cells after the used size are blank.
        var hasEmpty = array.UsedHeight < array.Height || array.UsedWidth < array.Width;
        for (var row = 0; row < array.UsedHeight; ++row)
        {
            for (var column = 0; column < array.UsedWidth; ++column)
            {
                ctx.ThrowIfCancelled();
                if (!array[row, column].ToText(ctx.Culture).TryPickT0(out var text, out error))
                    return false;

                if (text.Length == 0)
                    hasEmpty = true;
                else
                    texts.Add(Normalize(text, ignoresCase, isReversed));
            }
        }

        delimiters = new TextDelimiters(texts, hasEmpty, ignoresCase, isReversed);
        return true;
    }

    /// <summary>
    /// Find the delimiters in a text in the order of the search. They do not overlap.
    /// </summary>
    internal IEnumerable<(int Start, int End)> Find(CalcContext ctx, string text)
    {
        var searched = Normalize(text, _ignoresCase, _isReversed);
        var position = 0;
        while (true)
        {
            ctx.ThrowIfCancelled();
            var offset = searched.AsSpan(position).IndexOfAny(_firstCharacters);
            if (offset < 0)
                yield break;

            position += offset;
            var length = GetLength(searched.AsSpan(position));
            if (length == 0)
            {
                position++;
                continue;
            }

            yield return _isReversed ? (text.Length - position - length, text.Length - position) : (position, position + length);

            position += length;
        }
    }

    /// <summary>
    /// Get the length of the longest delimiter at the start of a text, or zero.
    /// </summary>
    private int GetLength(ReadOnlySpan<char> text)
    {
        foreach (var length in _lengths)
        {
            if (length <= text.Length && _delimiters.Contains(text[..length]))
                return length;
        }

        return 0;
    }

    /// <summary>
    /// The search from the end is a search from the start in the reversed text. The upper case has the same length.
    /// </summary>
    private static string Normalize(string text, bool ignoresCase, bool isReversed)
    {
        if (ignoresCase)
            text = text.ToUpperInvariant();

        return isReversed ? string.Create(text.Length, text, static (span, x) => { x.CopyTo(span); span.Reverse(); }) : text;
    }
}
