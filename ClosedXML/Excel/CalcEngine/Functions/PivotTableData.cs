using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Extensions;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The function <c>GETPIVOTDATA</c>. It finds the cell that shows a value of a pivot table and reads the cell. It does not
/// calculate a value from the source data. So a value that the pivot table does not show is <c>#REF!</c>.
/// </summary>
/// <remarks>
/// Only Excel writes the cells of a pivot table. The axes of a new or a changed pivot table have no items until Excel
/// refreshes the pivot table, so the function gives <c>#REF!</c>.
/// </remarks>
internal static class PivotTableData
{
    /// <summary>
    /// The text for the item without a value.
    /// </summary>
    private const string BlankItem = "(blank)";

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("GETPIVOTDATA", 2, 254, GetPivotData, FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Returns data stored in a PivotTable report
    }

    private static AnyValue GetPivotData(CalcContext ctx, Span<AnyValue> args)
    {
        if (args[0].TryPickError(out var error) || args[1].TryPickError(out error))
            return error;

        // Excel looks for an error in each name of a field before it looks for the pivot table.
        var filters = new List<(string FieldName, ScalarValue Item)>();
        for (var i = 2; i < args.Length; i += 2)
        {
            if (!GetText(ctx, args[i]).TryPickT0(out var fieldName, out error))
                return error;

            if (i + 1 == args.Length)
                return XLError.CellReference;

            filters.Add((fieldName, GetScalar(ctx, args[i + 1])));
        }

        // The old form of the function has the pivot table first and then a text with the names of the items.
        if (args[0].TryPickReference(out var oldFormReference, out _))
            return GetPivotTable(ctx, oldFormReference) is null ? XLError.CellReference : XLError.NoValueAvailable;

        if (!GetText(ctx, args[0]).TryPickT0(out var dataFieldName, out error))
            return error;

        if (!args[1].TryPickReference(out var reference, out _) || GetPivotTable(ctx, reference) is not { } pivotTable)
            return XLError.CellReference;

        if (FindDataCell(ctx, pivotTable, dataFieldName, filters) is not { } point)
            return XLError.CellReference;

        // The pivot table shows an empty cell for a combination of items without a record.
        var value = ctx.GetCellValue((XLWorksheet)pivotTable.Worksheet, point.Row, point.Column);
        return value.IsBlank ? 0 : value.ToAnyValue();
    }

    private static OneOf<string, XLError> GetText(CalcContext ctx, AnyValue arg) => GetScalar(ctx, arg).ToText(ctx.Culture);

    private static ScalarValue GetScalar(CalcContext ctx, AnyValue arg)
    {
        return arg.TryPickSingleOrMultiValue(out var scalar, out var array, ctx) ? scalar : array[0, 0];
    }

    /// <summary>
    /// Get the pivot table that has a cell of the reference.
    /// </summary>
    /// <returns><c>null</c>, if there is no pivot table or more than one.</returns>
    private static XLPivotTable? GetPivotTable(CalcContext ctx, Reference reference)
    {
        XLPivotTable? found = null;
        foreach (var area in reference.Areas)
        {
            var range = Area.FromRangeAddress(area);
            foreach (var pivotTable in (area.Worksheet ?? ctx.Worksheet).PivotTables)
            {
                if (pivotTable == found || pivotTable.Area.Intersect(range) is null)
                    continue;

                if (found is not null)
                    return null;

                found = pivotTable;
            }
        }

        return found;
    }

    private static Point? FindDataCell(CalcContext ctx, XLPivotTable pivotTable, string dataFieldName, List<(string FieldName, ScalarValue Item)> filters)
    {
        var comparer = XLTextComparer.Get(ctx.Culture);
        if (FindDataField(pivotTable, dataFieldName, comparer) is not { } dataFieldIndex)
            return null;

        // The positions of the items of each field in the request.
        var wantedItems = new Dictionary<int, HashSet<int>>();
        foreach (var (fieldName, item) in filters)
        {
            if (item.IsError || FindField(pivotTable, fieldName, comparer) is not { } fieldIndex)
                return null;

            var positions = FindItems(ctx, pivotTable, fieldIndex, item, comparer);

            // The request can have the same field again, but not with a different item.
            if (wantedItems.TryGetValue(fieldIndex, out var otherPositions))
                positions.IntersectWith(otherPositions);

            if (positions.Count == 0)
                return null;

            wantedItems[fieldIndex] = positions;
        }

        foreach (var pageField in pivotTable.Filters.Fields)
        {
            // The pivot table shows only the values for the selected item of a report filter.
            if (wantedItems.Remove(pageField.Field, out var positions) && (pageField.ItemIndex is not { } selected || !positions.Contains(selected)))
                return null;
        }

        foreach (var fieldIndex in wantedItems.Keys)
        {
            if (pivotTable.RowAxis.IndexOf(fieldIndex) < 0 && pivotTable.ColumnAxis.IndexOf(fieldIndex) < 0)
                return null;
        }

        if (FindAxisPosition(pivotTable, pivotTable.RowAxis, wantedItems, dataFieldIndex) is not { } row ||
            FindAxisPosition(pivotTable, pivotTable.ColumnAxis, wantedItems, dataFieldIndex) is not { } column)
            return null;

        var firstPoint = pivotTable.Area.FirstPoint;
        var point = new Point(firstPoint.Row + (int)pivotTable.FirstDataRow + row, firstPoint.Column + (int)pivotTable.FirstDataCol + column);
        return pivotTable.Area.Contains(point) ? point : null;
    }

    /// <summary>
    /// Find a data field with its name in the pivot table, or else with the name of its source field.
    /// </summary>
    private static int? FindDataField(XLPivotTable pivotTable, string name, XLTextComparer comparer)
    {
        var dataFields = pivotTable.DataFields;
        for (var i = 0; i < dataFields.Count; ++i)
        {
            if (comparer.Equals(dataFields[i].CustomName, name))
                return i;
        }

        for (var i = 0; i < dataFields.Count; ++i)
        {
            if (comparer.Equals(dataFields[i].SourceName, name))
                return i;
        }

        return null;
    }

    private static int? FindField(XLPivotTable pivotTable, string name, XLTextComparer comparer)
    {
        // A file can have a pivot table with fewer fields than its cache.
        var sourceNames = pivotTable.PivotCache.FieldNames;
        var count = Math.Min(sourceNames.Count, pivotTable.PivotFields.Count);
        for (var i = 0; i < count; ++i)
        {
            if (comparer.Equals(sourceNames[i], name) || comparer.Equals(pivotTable.PivotFields[i].Name, name))
                return i;
        }

        return null;
    }

    /// <summary>
    /// Find the positions of the visible items with the value in the items of a field.
    /// </summary>
    private static HashSet<int> FindItems(CalcContext ctx, XLPivotTable pivotTable, int fieldIndex, ScalarValue wanted, XLTextComparer comparer)
    {
        var positions = new HashSet<int>();
        var values = pivotTable.PivotCache.GetFieldValues(fieldIndex);
        if (!values.SupportsItems)
            return positions;

        var field = pivotTable.PivotFields[fieldIndex];
        var dateFormat = field.NumberFormatValue ?? values.NumberFormatValue;
        var hasText = false;
        for (var i = 0; i < field.Items.Count; ++i)
        {
            var item = field.Items[i];
            if (item.Hidden || item.GetValue() is not { } value)
                continue;

            if (!IsMatch(ctx, item, value, wanted, dateFormat, comparer))
                continue;

            // A field can have the number 5 and the text 5. The text "5" is then only the text.
            if (wanted.IsText && value.IsText && !hasText)
            {
                hasText = true;
                positions.Clear();
            }

            if (!hasText || value.IsText)
                positions.Add(i);
        }

        return positions;
    }

    private static bool IsMatch(CalcContext ctx, XLPivotFieldItem item, XLCellValue value, ScalarValue wanted, XLNumberFormat? dateFormat, XLTextComparer comparer)
    {
        if (!wanted.TryPickText(out var text, out _))
        {
            var scalar = ScalarValue.From(value, ctx.Use1904DateSystem);
            return (scalar.IsNumber && wanted.IsNumber && scalar.GetNumber() == wanted.GetNumber()) ||
                   (scalar.IsLogical && wanted.IsLogical && scalar.GetLogical() == wanted.GetLogical());
        }

        // The user can give an item a different name.
        if (item.ItemUserCaption is { } caption && comparer.Equals(caption, text))
            return true;

        return value.Type switch
        {
            XLDataType.Blank => comparer.Equals(BlankItem, text),
            XLDataType.Text => comparer.Equals(value.GetText(), text),
            XLDataType.Number or XLDataType.Boolean => ScalarValue.From(value, ctx.Use1904DateSystem).ToText(ctx.Culture).TryPickT0(out var itemText, out _) && comparer.Equals(itemText, text),
            XLDataType.DateTime => comparer.Equals(GetDateText(ctx, value, dateFormat), text),
            _ => false
        };
    }

    /// <summary>
    /// Get the text that the label of a date shows.
    /// </summary>
    private static string GetDateText(CalcContext ctx, XLCellValue value, XLNumberFormat? format)
    {
        CalculationRecorder.Current?.Locale();
        return format is { } numberFormat && !numberFormat.IsGeneralFormat()
            ? value.GetUnifiedNumber(ctx.Use1904DateSystem).ToExcelFormat(numberFormat.Format, ctx.Culture, ctx.Use1904DateSystem)
            : value.GetDateTime().ToString("d", ctx.Culture);
    }

    /// <summary>
    /// Find the row or the column of the data area that shows the wanted items.
    /// </summary>
    private static int? FindAxisPosition(XLPivotTable pivotTable, XLPivotTableAxis axis, Dictionary<int, HashSet<int>> wantedItems, int dataFieldIndex)
    {
        // An axis without a field has one item in a file. A change of the pivot table removes it.
        if (axis.Fields.Count == 0)
            return axis.Items.Count > 0 ? 0 : null;

        // The axis shows the grand total, if the request has no field of the axis.
        var isGrandTotal = false;
        foreach (var field in axis.Fields)
        {
            if (field.IsDataField)
                continue;

            if (wantedItems.ContainsKey(field))
            {
                isGrandTotal = false;
                break;
            }

            isGrandTotal = true;
        }

        for (var position = 0; position < axis.Items.Count; ++position)
        {
            var axisItem = axis.Items[position];
            var isMatch = isGrandTotal
                ? axisItem.ItemType == XLPivotItemType.Grand && (!axis.ContainsDataField || axisItem.DataItem == dataFieldIndex)
                : axisItem.ItemType is XLPivotItemType.Data or XLPivotItemType.Default && IsMatch(pivotTable, axis, axisItem, wantedItems, dataFieldIndex);
            if (isMatch)
                return position;
        }

        return null;
    }

    private static bool IsMatch(XLPivotTable pivotTable, XLPivotTableAxis axis, XLPivotFieldAxisItem axisItem, Dictionary<int, HashSet<int>> wantedItems, int dataFieldIndex)
    {
        var levels = axisItem.FieldItem;
        for (var level = 0; level < axis.Fields.Count; ++level)
        {
            var field = axis.Fields[level];
            var hasLevel = level < levels.Count && levels[level] != XLPivotFieldAxisItem.NoItem;
            if (field.IsDataField)
            {
                // The row or the column of a subtotal has a value field also without a level for it.
                if (axisItem.DataItem != dataFieldIndex || (!hasLevel && axisItem.ItemType != XLPivotItemType.Default))
                    return false;
            }
            else if (wantedItems.TryGetValue(field, out var positions) ? !hasLevel || !positions.Contains(levels[level]) : hasLevel)
            {
                return false;
            }
        }

        return axisItem.ItemType == XLPivotItemType.Default || levels.Count == axis.Fields.Count || ShowsSubtotal(pivotTable, axis, axisItem);
    }

    /// <summary>
    /// Does the row or the column with the label of an outer field also show the subtotal of the item?
    /// </summary>
    private static bool ShowsSubtotal(XLPivotTable pivotTable, XLPivotTableAxis axis, XLPivotFieldAxisItem axisItem)
    {
        var level = axisItem.FieldItem.Count - 1;
        if (level < 0 || axis.Fields[level].IsDataField || axisItem.FieldItem[level] == XLPivotFieldAxisItem.NoItem)
            return false;

        // The row or the column can show the result of a selected function, and it is not the value of the item.
        var field = pivotTable.PivotFields[axis.Fields[level]];
        if (field.Subtotals.Any(static function => function != XLSubtotalFunction.Automatic))
            return false;

        // A collapsed item shows its subtotal in each layout.
        return !field.Items[axisItem.FieldItem[level]].ShowDetails || (field.SubtotalTop && field.Subtotals.Count == 1);
    }
}
