using System;

namespace ClosedXML.Excel;

/// <summary>
/// The new indexes of the objects of a pivot table after a change. Each function gets the old index and returns the new one, or null
/// if the object is gone. An old index without an object stays as it is, if the function can't confuse it with a new index. The
/// default is that the objects keep their indexes.
/// </summary>
internal sealed class XLPivotIndexMap
{
    /// <summary>
    /// Map the index of a field. The index of the 'data' field is -2.
    /// </summary>
    internal Func<int, int?> Field { get; init; } = static field => field;

    /// <summary>
    /// Map the index of a data field.
    /// </summary>
    internal Func<int, int?> DataField { get; init; } = static dataField => dataField;

    /// <summary>
    /// Map the index of an item. The first argument is the old index of the field.
    /// </summary>
    internal Func<int, int, int?> Item { get; init; } = static (_, item) => item;

    /// <summary>
    /// Map the index of a shared item. The first argument is the old index of the field.
    /// </summary>
    internal Func<int, int, int?> SharedItem { get; init; } = static (_, sharedItem) => sharedItem;

    /// <summary>
    /// Map the position of an item in the sheet. The first argument is the old index of the field.
    /// </summary>
    internal Func<int, int, int?> ItemPosition { get; init; } = static (_, position) => position;

    /// <summary>
    /// Map the position of a field on an axis: the rows, the columns or the filters.
    /// </summary>
    internal Func<XLPivotAxis, int, int?> AxisPosition { get; init; } = static (_, position) => position;
}
