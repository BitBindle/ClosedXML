// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Cells;

namespace ClosedXML.Excel;

internal class XLPivotValueStyleFormat : XLPivotStyleFormatBase, IXLPivotValueStyleFormat
{
    /// <summary>
    /// A list of references that specify which data cells will be styled.
    /// A data cell will be styled, if it lies on all referenced fields.
    /// The term "lie on" means that either column or a row of data cell
    /// intersects a label cell of referenced field.
    /// </summary>
    private readonly List<FieldReference> _fieldReferences = new();

    public XLPivotValueStyleFormat(XLPivotTable pivotTable, FieldIndex fieldIndex)
        : base(pivotTable)
    {
        _fieldReferences.Add(CreateReference(fieldIndex));
    }

    #region IXLPivotValueStyleFormat members

    public IXLPivotValueStyleFormat AndWith(IXLPivotField field)
    {
        _fieldReferences.Add(CreateReference(field.Offset));
        return this;
    }

    public IXLPivotValueStyleFormat AndWith(IXLPivotField field, Predicate<XLCellValue>? predicate)
    {
        FieldIndex fieldIndex = field.Offset;
        if (fieldIndex.IsDataField)
            throw new ArgumentException("Field is a 'data' field.", nameof(field));

        if (predicate is null)
            return AndWith(field);

        // A pivot area reference without cacheIndex selects an item by its position in the field items.
        // It does not use the shared item index.
        var pivotField = PivotTable.PivotFields[fieldIndex];
        var filteredItems = pivotField.GetAllItems(predicate);
        _fieldReferences.Add(CreateReference(field.Offset, filteredItems.Select(static item => (item, item.GetValue()!.Value)).ToList()));
        return this;
    }

    public IXLPivotValueStyleFormat ForValueField(IXLPivotValue valueField)
    {
        var valuesIndex = PivotTable.DataFields.IndexOf(valueField);
        if (valuesIndex == -1)
            throw new ArgumentOutOfRangeException($"Field '{valueField.CustomName}' is not among value fields of the pivot table.");

        _fieldReferences.Add(CreateReference(FieldIndex.DataField, dataField: PivotTable.DataFields[valuesIndex]));
        return this;
    }

    #endregion IXLPivotValueStyleFormat members

    internal override XLPivotArea GetCurrentArea()
    {
        var area = new XLPivotArea();
        foreach (var fieldReference in _fieldReferences)
        {
            var fieldIndex = fieldReference.Field.Index;
            var reference = new XLPivotReference
            {
                Field = unchecked((uint?)fieldIndex.Value)
            };
            if (fieldReference.DataField is { } dataField)
                reference.AddFieldItem(GetDataFieldIndex(dataField));

            if (fieldReference.Items is { } items)
            {
                foreach (var position in GetPositions(fieldIndex, items))
                    reference.AddFieldItem(position);
            }

            area.AddReference(reference);
        }

        return area;
    }

    private uint GetDataFieldIndex(XLPivotDataField dataField)
    {
        var index = PivotTable.DataFields.ToList<XLPivotDataField>().IndexOf(dataField);
        return index >= 0
            ? (uint)index
            : throw new InvalidOperationException("The pivot table no longer has the value field of the format.");
    }

    private List<uint> GetPositions(FieldIndex fieldIndex, IReadOnlyList<(XLPivotFieldItem Item, XLCellValue Value)> items)
    {
        var positions = new List<uint>(items.Count);
        var itemPositions = new Dictionary<XLPivotFieldItem, uint>();
        foreach (var fieldItem in PivotTable.PivotFields[fieldIndex].Items)
            itemPositions.Add(fieldItem, (uint)itemPositions.Count);

        Dictionary<XLCellValue, uint>? valuePositions = null;
        foreach (var (item, value) in items)
        {
            // A refresh of the cache makes new items. The item of the new cache has the same value.
            if (!itemPositions.TryGetValue(item, out var position))
            {
                valuePositions ??= GetPositionsOfValues(itemPositions);
                if (!valuePositions.TryGetValue(value, out position))
                    throw new InvalidOperationException($"The pivot table no longer has the item '{value}' of the format.");
            }

            positions.Add(position);
        }

        // Excel writes the items in the order of the field. After a refresh, two old items with the same value have one new item.
        return positions.Distinct().Order().ToList();
    }

    private static Dictionary<XLCellValue, uint> GetPositionsOfValues(Dictionary<XLPivotFieldItem, uint> itemPositions)
    {
        var positions = new Dictionary<XLCellValue, uint>(XLCellValueComparer.OrdinalIgnoreCase);
        foreach (var (item, position) in itemPositions)
        {
            // A subtotal has no value.
            if (item.GetValue() is { } value)
                positions.TryAdd(value, position);
        }

        return positions;
    }

    private FieldReference CreateReference(
        FieldIndex fieldIndex,
        IReadOnlyList<(XLPivotFieldItem Item, XLCellValue Value)>? items = null,
        XLPivotDataField? dataField = null)
    {
        return new FieldReference(new XLPivotFieldLink(PivotTable, fieldIndex), items, dataField);
    }

    /// <summary>
    /// A selected field, with its selected items or its selected data field. It has the objects and not their indexes, because the
    /// indexes can change.
    /// </summary>
    private record FieldReference(
        XLPivotFieldLink Field,
        IReadOnlyList<(XLPivotFieldItem Item, XLCellValue Value)>? Items,
        XLPivotDataField? DataField);
}
