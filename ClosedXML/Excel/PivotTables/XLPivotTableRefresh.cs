using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Cells;

namespace ClosedXML.Excel;

/// <summary>
/// The fields, the items and the data fields of a pivot table before a refresh of its cache or a change to a different cache. The class
/// finds the new indexes of the objects. A field has the same name in the new cache, and an item has the same value.
/// </summary>
internal sealed class XLPivotTableRefresh
{
    /// <summary>
    /// The first value that is not an index of an item, but has a special meaning in the file format.
    /// </summary>
    private const int FirstSpecialItem = 1048828;

    private readonly XLPivotTable _pivotTable;
    private readonly IReadOnlyList<(string Name, XLPivotCacheValues Values)> _oldCacheFields;
    private readonly XLPivotFieldItem[][] _oldItems;
    private readonly XLPivotDataField[] _oldDataFields;
    private readonly Dictionary<XLPivotAxis, FieldIndex[]> _oldAxes;
    private readonly Dictionary<int, Dictionary<XLCellValue, int>> _newSharedItems = new();
    private readonly Dictionary<int, List<XLCellValue>> _oldSharedValues = new();
    private readonly Dictionary<int, Dictionary<int, int>> _newItems = new();

    internal XLPivotTableRefresh(XLPivotTable pivotTable, IReadOnlyList<(string Name, XLPivotCacheValues Values)> oldCacheFields)
    {
        _pivotTable = pivotTable;
        _oldCacheFields = oldCacheFields;

        // The change removes the old fields from the axes, and thus it changes their items.
        _oldItems = pivotTable.PivotFields.Select(static field => field.Items.ToArray()).ToArray();
        _oldDataFields = pivotTable.DataFields.ToArray<XLPivotDataField>();
        _oldAxes = GetAxes();
    }

    /// <summary>
    /// Get the new indexes. The pivot table must already have its new fields.
    /// </summary>
    internal XLPivotIndexMap CreateIndexMap()
    {
        var newAxes = GetAxes();
        var isValuesFieldRemoved = HasValuesField(_oldAxes) && !HasValuesField(newAxes);
        return new XLPivotIndexMap
        {
            Field = field => field == FieldIndex.DataField.Value ? isValuesFieldRemoved ? null : field : GetNewField(field),
            DataField = dataField => dataField < _oldDataFields.Length
                ? ToIndex(_pivotTable.DataFields.ToList<XLPivotDataField>().IndexOf(_oldDataFields[dataField]))
                : null,
            Item = GetNewItem,
            SharedItem = GetNewSharedItem,
            ItemPosition = (field, position) => GetNewField(field) is { } newField && position < _pivotTable.PivotFields[newField].Items.Count ? position : null,
            AxisPosition = (axis, position) =>
            {
                if (position >= _oldAxes[axis].Length)
                    return null;

                var field = _oldAxes[axis][position];
                FieldIndex? newField = field.IsDataField ? field : GetNewField(field) is { } index ? index : null;
                return newField is not null ? ToIndex(newAxes[axis].ToList().IndexOf(newField.Value)) : null;
            },
        };
    }

    private Dictionary<XLPivotAxis, FieldIndex[]> GetAxes() => new()
    {
        { XLPivotAxis.AxisRow, _pivotTable.RowAxis.Fields.ToArray() },
        { XLPivotAxis.AxisCol, _pivotTable.ColumnAxis.Fields.ToArray() },
        { XLPivotAxis.AxisPage, _pivotTable.Filters.Fields.Select(static field => (FieldIndex)field.Field).ToArray() },
    };

    private static bool HasValuesField(Dictionary<XLPivotAxis, FieldIndex[]> axes)
    {
        return axes.Values.Any(static fields => fields.Contains(FieldIndex.DataField));
    }

    private int? GetNewField(int oldField)
    {
        return oldField >= 0 && oldField < _oldCacheFields.Count && _pivotTable.PivotCache.TryGetFieldIndex(_oldCacheFields[oldField].Name, out var newField)
            ? newField
            : null;
    }

    private int? GetNewItem(int oldField, int oldItem)
    {
        if (GetNewField(oldField) is not { } newField)
            return null;

        if (oldItem >= FirstSpecialItem)
            return oldItem;

        if (oldField >= _oldItems.Length || oldItem < 0 || oldItem >= _oldItems[oldField].Length)
            return null;

        var item = _oldItems[oldField][oldItem];
        var newItems = _pivotTable.PivotFields[newField].Items;
        if (item.ItemIndex is not { } oldSharedItem)
            return ToIndex(newItems.ToList().FindIndex(newItem => newItem.ItemType == item.ItemType));

        if (GetNewSharedItem(oldField, oldSharedItem) is not { } newSharedItem)
            return null;

        if (!_newItems.TryGetValue(newField, out var positions))
        {
            positions = new Dictionary<int, int>();
            for (var i = 0; i < newItems.Count; ++i)
            {
                if (newItems[i].ItemIndex is { } sharedItem)
                    positions.TryAdd(sharedItem, i);
            }

            _newItems.Add(newField, positions);
        }

        return positions.TryGetValue(newSharedItem, out var position) ? position : null;
    }

    private int? GetNewSharedItem(int oldField, int oldSharedItem)
    {
        if (GetNewField(oldField) is not { } newField || oldSharedItem < 0 || oldSharedItem >= _oldCacheFields[oldField].Values.SharedCount)
            return null;

        if (!_newSharedItems.TryGetValue(newField, out var indexes))
        {
            // Two shared items can have the same value in a file. The first one is the item of the value.
            indexes = new Dictionary<XLCellValue, int>(XLCellValueComparer.OrdinalIgnoreCase);
            var index = 0;
            foreach (var value in _pivotTable.PivotCache.GetFieldValues(newField).SharedItems.GetCellValues())
                indexes.TryAdd(value, index++);

            _newSharedItems.Add(newField, indexes);
        }

        if (!_oldSharedValues.TryGetValue(oldField, out var oldValues))
        {
            oldValues = _oldCacheFields[oldField].Values.GetSharedValues(_pivotTable.PivotCache.GetFieldValues(newField)).ToList();
            _oldSharedValues.Add(oldField, oldValues);
        }

        return indexes.TryGetValue(oldValues[oldSharedItem], out var newSharedItem) ? newSharedItem : null;
    }

    private static int? ToIndex(int index) => index >= 0 ? index : null;
}
