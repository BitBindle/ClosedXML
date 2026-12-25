using System;

namespace ClosedXML.Excel;

/// <summary>
/// A link from an object of the API to a field of a pivot table. The user can keep the object, but the field can get a different
/// index after a refresh of the cache. A field keeps its name, so the link finds the field by its name.
/// </summary>
internal sealed class XLPivotFieldLink
{
    private readonly XLPivotTable _pivotTable;

    internal XLPivotFieldLink(XLPivotTable pivotTable, FieldIndex index)
    {
        _pivotTable = pivotTable;
        SourceName = index.IsDataField ? XLConstants.PivotTable.ValuesSentinalLabel : pivotTable.PivotCache.FieldNames[index];
    }

    /// <summary>
    /// The name of the field in the cache, or <see cref="XLConstants.PivotTable.ValuesSentinalLabel"/> for the 'data' field.
    /// </summary>
    internal string SourceName { get; }

    /// <summary>
    /// The current index of the field.
    /// </summary>
    /// <exception cref="InvalidOperationException">The cache no longer has the field.</exception>
    internal FieldIndex Index => _pivotTable.TryGetSourceNameFieldIndex(SourceName, out var index)
        ? index
        : throw new InvalidOperationException($"The pivot table no longer has the field '{SourceName}'.");
}
