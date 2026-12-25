using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;

namespace ClosedXML.Excel.InsertData;

/// <summary>
/// A sequence whose first record a reader can get before the other records. The source can allow only one enumeration, so the
/// next <see cref="ReadAll"/> continues the enumeration that gave the first record.
/// </summary>
internal sealed class RecordSequence<T>(IEnumerable<T> source) : IDisposable
{
    private IEnumerator<T>? _started;
    private bool _hasFirst;
    private T? _first;

    internal bool TryGetFirst([MaybeNullWhen(false)] out T first)
    {
        if (_started is null)
        {
            var records = source.GetEnumerator();
            try
            {
                _hasFirst = records.MoveNext();
                _first = _hasFirst ? records.Current : default;
                _started = records;
            }
            finally
            {
                if (_started is null)
                    records.Dispose();
            }
        }

        first = _first;
        return _hasFirst;
    }

    internal IEnumerable<T> ReadAll()
    {
        var hasFirst = TryGetFirst(out var first);
        using var records = _started!;
        _started = null;
        _first = default;
        if (!hasFirst)
            yield break;

        yield return first!;
        while (records.MoveNext())
            yield return records.Current;
    }

    /// <summary>
    /// Ends the enumeration if an exception came after the read of the first record and before <see cref="ReadAll"/>.
    /// </summary>
    public void Dispose()
    {
        _started?.Dispose();
        _started = null;
        _first = default;
    }
}
