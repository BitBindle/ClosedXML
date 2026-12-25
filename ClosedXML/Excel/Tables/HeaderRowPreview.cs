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
    private readonly List<string> _texts;

    /// <summary>
    /// Does a formula give the text? Its name depends on the other texts, so the class does not keep that name.
    /// </summary>
    private readonly List<bool> _isCalculated;

    /// <param name="table">The table whose header row gets new values.</param>
    /// <param name="newCells">The new rows. Their cells are blank before the write of the values.</param>
    internal HeaderRowPreview(XLTable table, Area newCells)
    {
        _firstColumn = table.Area.LeftColumn;

        // The insert of the rows does not change the names that the table already read. Else the table reads the new cells.
        var headerRow = table.Area.SliceFromTop(1);
        _texts = table.CachedFieldNames ?? headerRow
            .Select(point => newCells.Contains(point) ? string.Empty : table.Worksheet.Cell(point).CachedValue.ToString(CultureInfo.CurrentCulture))
            .ToList();
        _isCalculated = headerRow
            .Select(point => !newCells.Contains(point) && XLTable.IsCalculated(table.Worksheet.Cell(point)))
            .ToList();
    }

    /// <summary>
    /// Writes values to adjacent cells in one step.
    /// </summary>
    /// <param name="firstColumn">The sheet column of the first value.</param>
    /// <param name="values">The values. The method ignores the values beside the table.</param>
    /// <param name="hasQuotePrefix">Is a <c>'</c> at the start of a text a quote prefix, that the cell does not keep?</param>
    /// <exception cref="ArgumentException">The write gives two fields the same name.</exception>
    internal void Write(int firstColumn, IReadOnlyList<XLCellValue> values, bool hasQuotePrefix)
    {
        // A header row can already have equal texts. The write does not check such a table, because it can correct the texts.
        var hasUniqueNames = XLTable.HasUniqueNames(_texts.Where((_, i) => !_isCalculated[i]).ToList());
        var names = hasUniqueNames ? XLTable.GetFieldNames(_texts, _isCalculated) : _texts;
        for (var i = 0; i < values.Count; ++i)
        {
            var index = firstColumn + i - _firstColumn;
            if (index < 0 || index >= names.Count)
                continue;

            names[index] = XLTable.GetHeaderText(values[i], hasQuotePrefix);
            _texts[index] = names[index];
            _isCalculated[index] = false;
        }

        if (!hasUniqueNames)
            return;

        // The method throws if two names are equal. A new value also can't be the name of a formula result.
        names = XLTable.GetFieldNames(names);
        for (var i = 0; i < names.Count; ++i)
        {
            if (!_isCalculated[i])
                _texts[i] = names[i];
        }
    }

    /// <summary>
    /// Writes a formula to a cell. The cell keeps its text until the next calculation.
    /// </summary>
    internal void WriteFormula(int column)
    {
        var index = column - _firstColumn;
        if (index >= 0 && index < _isCalculated.Count)
            _isCalculated[index] = true;
    }
}
