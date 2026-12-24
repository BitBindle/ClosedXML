using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Utils;

namespace ClosedXML.Excel;

/// <summary>
/// The copy of the format that the empty cells of a range have from their row, column or sheet. The rows, columns and the
/// sheet of the target can have other formats.
/// </summary>
internal sealed class EmptyCellFormatCopy
{
    private readonly XLWorksheet _source;
    private readonly Area _sourceArea;
    private readonly XLWorksheet _target;
    private readonly Area _targetArea;

    private EmptyCellFormatCopy(XLWorksheet source, Area sourceArea, XLWorksheet target, Area targetArea)
    {
        _source = source;
        _sourceArea = sourceArea;
        _target = target;
        _targetArea = targetArea;
    }

    /// <summary>
    /// Keep the visible format of the cells that have no format of their own. Call it after the copy of the used cells.
    /// </summary>
    /// <param name="source">The sheet of the copied range.</param>
    /// <param name="sourceArea">The area of the copied range.</param>
    /// <param name="target">The sheet of the copy. It is not <paramref name="source"/>.</param>
    /// <param name="targetArea">The area of the copy. It has the part of the copy that is in the sheet.</param>
    internal static void Copy(XLWorksheet source, Area sourceArea, XLWorksheet target, Area targetArea)
    {
        new EmptyCellFormatCopy(source, sourceArea, target, targetArea).Copy();
    }

    private void Copy()
    {
        // A copy of full rows can change the format of the row. Then the cells beside the copy keep their format.
        var canSetRows = _sourceArea.Width == XLHelper.MaxColumnNumber;
        var segments = GetSegments(canSetRows);
        if (_sourceArea.Height == XLHelper.MaxRowNumber && _targetArea.Height > _targetArea.TopRow - 1)
            CopyToColumns(segments);

        var rowsWithFormat = GetRowsWithFormat();
        foreach (var rowNumber in rowsWithFormat)
            CopyToRow(rowNumber, GetRowFormat(_source, rowNumber - _targetArea.TopRow + _sourceArea.TopRow), segments, canSetRows);

        if (segments.All(segment => HasSameLook(segment.Copied, segment.Column)))
            return;

        for (var rowNumber = _targetArea.TopRow; rowNumber <= _targetArea.BottomRow; ++rowNumber)
        {
            if (!rowsWithFormat.Contains(rowNumber))
                CopyToRow(rowNumber, null, segments, canSetRows);
        }
    }

    /// <summary>
    /// Get the columns of the target in groups with the same formats.
    /// </summary>
    private List<Segment> GetSegments(bool withColumnsBesideCopy)
    {
        var columnShift = _targetArea.LeftColumn - _sourceArea.LeftColumn;
        var firstColumn = withColumnsBesideCopy ? XLHelper.MinColumnNumber : _targetArea.LeftColumn;
        var lastColumn = _targetArea.RightColumn;
        var sourceColumns = _source.Internals.ColumnsCollection;
        var targetColumns = _target.Internals.ColumnsCollection;
        var formats = new Dictionary<XLCellFormatValue, XLCellFormatValue>(ReferenceEqualityComparer<XLCellFormatValue>.Instance);

        var segments = new List<Segment>();
        foreach (var column in GetFirstColumns())
        {
            var targetFormat = targetColumns.GetFormat(column) ?? _target.GetFormat();
            var copiedFormat = column >= _targetArea.LeftColumn
                ? GetTargetFormat(sourceColumns.GetFormat(column - columnShift) ?? _source.GetFormat())
                : null;
            if (segments.Count > 0)
            {
                var previous = segments[^1];
                if (ReferenceEquals(previous.Column, targetFormat) && ReferenceEquals(previous.Copied, copiedFormat))
                    continue;

                segments[^1] = previous with { LastColumn = column - 1 };
            }

            segments.Add(new Segment(column, lastColumn, copiedFormat, targetFormat));
        }

        return segments;

        IEnumerable<int> GetFirstColumns()
        {
            var width = lastColumn - firstColumn + 1;
            if (width <= sourceColumns.Count + targetColumns.Count)
                return Enumerable.Range(firstColumn, width);

            var columns = new SortedSet<int> { firstColumn, _targetArea.LeftColumn };
            foreach (var column in sourceColumns.Keys)
                AddColumn(column + columnShift);

            foreach (var column in targetColumns.Keys)
                AddColumn(column);

            if (sourceColumns.Tail is { } sourceTail)
                AddIfInside(sourceTail.FirstColumn + columnShift);

            if (targetColumns.Tail is { } targetTail)
                AddIfInside(targetTail.FirstColumn);

            return columns;

            void AddColumn(int column)
            {
                AddIfInside(column);
                AddIfInside(column + 1);
            }

            void AddIfInside(int column)
            {
                if (column >= firstColumn && column <= lastColumn)
                    columns.Add(column);
            }
        }

        XLCellFormatValue GetTargetFormat(XLCellFormatValue format)
        {
            if (!formats.TryGetValue(format, out var targetFormat))
            {
                targetFormat = _target.Workbook.Styles.GetRegisteredCellFormat(format);
                formats.Add(format, targetFormat);
            }

            return targetFormat;
        }
    }

    /// <summary>
    /// Set the formats of the columns for a copy of full columns. A format for each cell would need up to 1 048 576 cells.
    /// </summary>
    private void CopyToColumns(List<Segment> segments)
    {
        var formatSlice = _target.Internals.CellsCollection.FormatSlice;
        for (var i = 0; i < segments.Count; ++i)
        {
            var segment = segments[i];
            if (segment.Copied is null || HasSameLook(segment.Copied, segment.Column))
                continue;

            for (var column = segment.FirstColumn; column <= segment.LastColumn; ++column)
            {
                for (var row = XLHelper.MinRowNumber; row < _targetArea.TopRow; ++row)
                {
                    if (GetRowFormat(_target, row) is null)
                        SetFormat(formatSlice, new Point(row, column), segment.Column);
                }

                _target.Column(column, false).FormatValue = segment.Copied;
            }

            segments[i] = segment with { Column = segment.Copied };
        }
    }

    /// <summary>
    /// Get the rows of the target that have a format or are a copy of a row with a format.
    /// </summary>
    private HashSet<int> GetRowsWithFormat()
    {
        var rows = new HashSet<int>();
        AddRows(_source, _sourceArea.TopRow);
        AddRows(_target, _targetArea.TopRow);
        return rows;

        void AddRows(XLWorksheet sheet, int topRow)
        {
            var sheetRows = sheet.Internals.RowsCollection;
            if (_targetArea.Height <= sheetRows.Count)
            {
                for (var i = 0; i < _targetArea.Height; ++i)
                {
                    if (GetRowFormat(sheet, topRow + i) is not null)
                        rows.Add(_targetArea.TopRow + i);
                }

                return;
            }

            foreach (var (rowNumber, row) in sheetRows)
            {
                if (row.FormatValue is not null && rowNumber >= topRow && rowNumber < topRow + _targetArea.Height)
                    rows.Add(rowNumber - topRow + _targetArea.TopRow);
            }
        }
    }

    private void CopyToRow(int rowNumber, XLCellFormatValue? sourceRowFormat, List<Segment> segments, bool canSetRow)
    {
        var copiedRowFormat = sourceRowFormat is null ? null : _target.Workbook.Styles.GetRegisteredCellFormat(sourceRowFormat);
        var oldRowFormat = GetRowFormat(_target, rowNumber);
        var newRowFormat = oldRowFormat;
        if (canSetRow)
        {
            newRowFormat = GetRowFormatWithFewestCells();
            if (!ReferenceEquals(newRowFormat, oldRowFormat))
                _target.Row(rowNumber, false).FormatValue = newRowFormat;
        }

        var formatSlice = _target.Internals.CellsCollection.FormatSlice;
        foreach (var segment in segments)
        {
            var format = GetVisibleFormat(segment);
            if (HasSameLook(format, newRowFormat ?? segment.Column))
                continue;

            for (var column = segment.FirstColumn; column <= segment.LastColumn; ++column)
                SetFormat(formatSlice, new Point(rowNumber, column), format);
        }

        return;

        XLCellFormatValue GetVisibleFormat(Segment segment)
        {
            if (segment.Copied is null)
                return oldRowFormat ?? segment.Column;

            return copiedRowFormat ?? segment.Copied;
        }

        XLCellFormatValue? GetRowFormatWithFewestCells()
        {
            var bestFormat = oldRowFormat;
            var fewestCells = CountCells(oldRowFormat);
            Compare(null);
            if (copiedRowFormat is not null)
            {
                Compare(copiedRowFormat);
            }
            else
            {
                foreach (var segment in segments)
                    Compare(segment.Copied);
            }

            return bestFormat;

            void Compare(XLCellFormatValue? rowFormat)
            {
                if (fewestCells == 0)
                    return;

                var cells = CountCells(rowFormat);
                if (cells < fewestCells)
                    (bestFormat, fewestCells) = (rowFormat, cells);
            }
        }

        int CountCells(XLCellFormatValue? rowFormat)
        {
            var count = 0;
            foreach (var segment in segments)
            {
                if (!HasSameLook(GetVisibleFormat(segment), rowFormat ?? segment.Column))
                    count += segment.LastColumn - segment.FirstColumn + 1;
            }

            return count;
        }
    }

    private static XLCellFormatValue? GetRowFormat(XLWorksheet sheet, int rowNumber)
    {
        return sheet.Internals.RowsCollection.TryGetValue(rowNumber, out var row) ? row.FormatValue : null;
    }

    private static void SetFormat(FormatSlice formatSlice, Point point, XLCellFormatValue format)
    {
        // The copy of the used cells already set the format of a used cell.
        if (formatSlice.GetFormat(point) is null)
            formatSlice.Set(point, format);
    }

    /// <summary>
    /// Do the formats differ only in their cell style? Two workbooks have different cell styles, but an empty cell looks
    /// the same. The styles of the target have only one instance for the same component.
    /// </summary>
    private static bool HasSameLook(XLCellFormatValue? lhs, XLCellFormatValue rhs)
    {
        if (lhs is null || ReferenceEquals(lhs, rhs))
            return true;

        return lhs.NumberFormat.Equals(rhs.NumberFormat) &&
               ReferenceEquals(lhs.Alignment, rhs.Alignment) &&
               ReferenceEquals(lhs.Protection, rhs.Protection) &&
               ReferenceEquals(lhs.Font, rhs.Font) &&
               ReferenceEquals(lhs.Fill, rhs.Fill) &&
               ReferenceEquals(lhs.Border, rhs.Border) &&
               lhs.IncludeQuotePrefix == rhs.IncludeQuotePrefix;
    }

    /// <summary>
    /// Columns of the target with the same formats.
    /// </summary>
    /// <param name="FirstColumn">The first column.</param>
    /// <param name="LastColumn">The last column.</param>
    /// <param name="Copied">
    /// The format of an empty cell in the source, if its row has no format. The value is <c>null</c> for columns beside the copy.
    /// </param>
    /// <param name="Column">The format of an empty cell in the target, if its row has no format.</param>
    private readonly record struct Segment(int FirstColumn, int LastColumn, XLCellFormatValue? Copied, XLCellFormatValue Column);
}
