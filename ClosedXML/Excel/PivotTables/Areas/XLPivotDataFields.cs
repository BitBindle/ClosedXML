using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// A collection of <see cref="XLPivotDataField"/>.
/// </summary>
internal class XLPivotDataFields : IXLPivotValues, IReadOnlyList<XLPivotDataField>
{
    private readonly XLPivotTable _pivotTable;

    /// <summary>
    /// Fields displayed in the data area of the pivot table, in the order fields are displayed.
    /// </summary>
    private readonly List<XLPivotDataField> _fields = new();

    internal XLPivotDataFields(XLPivotTable pivotTable)
    {
        _pivotTable = pivotTable;
    }

    public int Count => _fields.Count;

    public XLPivotDataField this[int index] => _fields[index];

    #region IXLPivotValues

    public IXLPivotValue Add(string sourceName)
    {
        return AddField(sourceName, sourceName);
    }

    public IXLPivotValue Add(string sourceName, string customName)
    {
        return AddField(sourceName, customName);
    }

    public void Clear()
    {
        var removedFields = _fields.ToArray();
        _fields.Clear();
        _pivotTable.UpdateFormatIndexes(new XLPivotIndexMap
        {
            DataField = dataField => dataField < removedFields.Length ? null : dataField
        });
        foreach (var pivotField in _pivotTable.PivotFields)
            RemoveRank(pivotField);

        OnFieldsRemoved(removedFields);
    }

    public bool Contains(string customName)
    {
        return IndexOf(customName) != -1;
    }

    public bool Contains(IXLPivotValue pivotValue)
    {
        return Contains(pivotValue.CustomName);
    }

    public IXLPivotValue Get(string customName)
    {
        var dataField = _fields.SingleOrDefault(x => XLHelper.NameComparer.Equals(x.CustomName, customName));
        if (dataField is null)
        {
            throw new KeyNotFoundException($"Unable to find data field for '{customName}'.");
        }

        return dataField;
    }

    public IXLPivotValue Get(int index)
    {
        return _fields[index];
    }

    public int IndexOf(string customName)
    {
        return _fields.FindIndex(x => XLHelper.NameComparer.Equals(x.CustomName, customName));
    }

    public int IndexOf(IXLPivotValue pivotValue)
    {
        return IndexOf(pivotValue.CustomName);
    }

    public void Remove(string customName)
    {
        var index = IndexOf(customName);
        if (index == -1)
            return;

        var dataField = _fields[index];
        _fields.RemoveAt(index);
        _pivotTable.UpdateFormatIndexes(new XLPivotIndexMap
        {
            DataField = oldIndex => oldIndex == index ? null : oldIndex > index ? oldIndex - 1 : oldIndex
        });

        // The rank of a field has the index of a data field. Excel repairs a file with a wrong index.
        foreach (var pivotField in _pivotTable.PivotFields)
        {
            if (pivotField.RankBy == index)
                RemoveRank(pivotField);
            else if (pivotField.RankBy > index)
                pivotField.RankBy--;
        }

        OnFieldsRemoved(dataField);
    }

    IEnumerator<IXLPivotValue> IEnumerable<IXLPivotValue>.GetEnumerator()
    {
        return GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }

    #endregion

    internal XLPivotDataField AddField(string sourceName, string? customName)
    {
        if (!_pivotTable.TryGetSourceNameFieldIndex(sourceName, out var fieldIndex))
        {
            var validNames = string.Join("','", _pivotTable.PivotCache.FieldNames);
            throw new ArgumentOutOfRangeException(nameof(sourceName), $"Field '{sourceName}' is not in the fields of a pivot cache. Should be one of '{validNames}'.");
        }

        if (fieldIndex.IsDataField)
            throw new ArgumentException("'Values' field can be used only on row or column axis.");

        var dataField = new XLPivotDataField(_pivotTable, fieldIndex.Value)
        {
            DataFieldName = customName,
        };
        AddFieldAndUpdateAxes(dataField);
        return dataField;
    }

    internal void AddFieldAndUpdateAxes(XLPivotDataField dataField)
    {
        AddField(dataField);

        _pivotTable.EnsureDataFieldOnAxis();
        _pivotTable.RowAxis.OnDataFieldAdded();
        _pivotTable.ColumnAxis.OnDataFieldAdded();
    }

    internal void AddField(XLPivotDataField dataField)
    {
        // Excel invariant - data field must have the flag if and only if it is in the data fields collection.
        _fields.Add(dataField);
        _pivotTable.PivotFields[dataField.Field].DataField = true;
    }

    private static void RemoveRank(XLPivotTableField pivotField)
    {
        if (pivotField.RankBy is null)
            return;

        pivotField.RankBy = null;
        pivotField.AutoShow = false;
    }

    private void OnFieldsRemoved(params ReadOnlySpan<XLPivotDataField> removedFields)
    {
        // A pivot field can have several values. It can also be on an axis at the same time. The
        // removal of a value does not change the axis.
        foreach (var removedField in removedFields)
        {
            removedField.OnRemoved(removedField.SourceName);
            var isStillUsed = _fields.Exists(f => f.Field == removedField.Field);
            _pivotTable.PivotFields[removedField.Field].DataField = isStillUsed;
        }

        _pivotTable.RowAxis.OnDataFieldsRemoved(_fields.Count);
        _pivotTable.ColumnAxis.OnDataFieldsRemoved(_fields.Count);
    }

    public IEnumerator<XLPivotDataField> GetEnumerator()
    {
        return _fields.GetEnumerator();
    }
}
