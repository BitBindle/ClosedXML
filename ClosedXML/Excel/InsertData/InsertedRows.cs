using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.InsertData;

/// <summary>
/// The values of new table rows. The object has all values in memory, so the insert does not read the records.
/// </summary>
internal sealed class InsertedRows
{
    private InsertedRows(IReadOnlyList<IReadOnlyList<XLCellValue>> rows, int propCount)
    {
        Rows = rows;
        PropCount = propCount;
        ColumnCount = rows.Aggregate(propCount, static (max, row) => Math.Max(max, row.Count));
    }

    internal IReadOnlyList<IReadOnlyList<XLCellValue>> Rows { get; }

    /// <summary>
    /// The number of cells that the insert writes at least in each row.
    /// </summary>
    internal int PropCount { get; }

    /// <summary>
    /// The number of cells in the longest row.
    /// </summary>
    internal int ColumnCount { get; }

    /// <summary>
    /// Reads each record one time.
    /// </summary>
    internal static InsertedRows Read(IInsertDataReader reader, bool transpose, int recordCount)
    {
        var (rows, propCount) = XLWorksheet.GetInsertedRows(reader, addHeadings: false, transpose);
        var rowList = new List<IReadOnlyList<XLCellValue>>(transpose ? 0 : recordCount);
        foreach (var row in rows)
            rowList.Add(row as IReadOnlyList<XLCellValue> ?? row.ToArray());

        return new InsertedRows(rowList, propCount);
    }

    /// <summary>
    /// The new rows can write header cells of a different table, because the data can have more columns than its table. Throw when
    /// the new cells give two fields of a different table the same name.
    /// </summary>
    /// <param name="table">The table that gets the rows.</param>
    /// <param name="isAppend">Are the rows below the data rows of the table? If not, they replace the data rows.</param>
    internal void ThrowIfHeaderOfOtherTableRepeatsName(XLTable table, bool isAppend)
    {
        var area = table.Area;
        var firstRow = isAppend
            ? area.BottomRow + (table.ShowTotalsRow ? 0 : 1) + (table.IsLoadedWithoutData ? 1 : 0)
            : area.TopRow + (table.ShowHeaderRow ? 1 : 0);
        foreach (XLTable otherTable in table.Worksheet.Tables)
        {
            if (!otherTable.ShowHeaderRow || !otherTable.RangeAddress.IsValid)
                continue;

            // The insert moves a table below. If it can't move the table, the new rows are not in the sheet.
            if (otherTable.Area.LeftColumn <= area.RightColumn)
                continue;

            var headerRow = otherTable.Area.TopRow;
            if (headerRow < firstRow || headerRow >= firstRow + Rows.Count)
                continue;

            var preview = new HeaderRowPreview(otherTable, new Area(firstRow, area.LeftColumn, firstRow + Rows.Count - 1, area.RightColumn));
            WriteRow(preview, Rows[headerRow - firstRow], area.LeftColumn);
        }
    }

    private void WriteRow(HeaderRowPreview preview, IReadOnlyList<XLCellValue> row, int firstColumn)
    {
        // The insert clears the cells after the last value of a short row.
        var values = row.ToList();
        while (values.Count < PropCount)
            values.Add(Blank.Value);

        preview.Write(firstColumn, values, hasQuotePrefix: true);
    }
}
