using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// The names of the fields of a table while new rows of a different table write its header row. The class does the steps of the
/// write without a change of the sheet, so the insert can throw before its first change.
/// </summary>
internal sealed class HeaderRowPreview
{
    private readonly int _firstColumn;
    private List<string> _names;

    /// <param name="table">The table whose header row gets new values.</param>
    /// <param name="newCells">The new rows. Their cells are blank before the write of the values.</param>
    internal HeaderRowPreview(XLTable table, Area newCells)
    {
        _firstColumn = table.Area.LeftColumn;

        // The insert of the rows does not change the names that the table already read. Else the table reads the new cells.
        _names = table.CachedFieldNames ?? table.Area.SliceFromTop(1)
            .Select(point => newCells.Contains(point) ? string.Empty : GetName(table.Worksheet.Cell(point).CachedValue))
            .ToList();
    }

    /// <summary>
    /// Writes values to adjacent cells in one step.
    /// </summary>
    /// <param name="firstColumn">The sheet column of the first value.</param>
    /// <param name="values">The values. The method ignores the values beside the table.</param>
    /// <exception cref="ArgumentException">The write gives two fields the same name.</exception>
    internal void Write(int firstColumn, IReadOnlyList<XLCellValue> values)
    {
        // A header row can already have equal texts. The write does not check such a table, because it can correct the texts.
        var hasUniqueNames = XLTable.HasUniqueNames(_names);
        if (hasUniqueNames)
            _names = XLTable.GetFieldNames(_names);

        for (var i = 0; i < values.Count; ++i)
        {
            var index = firstColumn + i - _firstColumn;
            if (index >= 0 && index < _names.Count)
                _names[index] = GetName(values[i]);
        }

        // The method throws if two names are equal.
        if (hasUniqueNames)
            _names = XLTable.GetFieldNames(_names);
    }

    private static string GetName(XLCellValue value) => XLTable.GetHeaderText(value);
}
