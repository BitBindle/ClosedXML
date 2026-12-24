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
        // A copy of the full sheet gives the sheet the format of the last column. A new row then also has this format.
        if (_sourceArea == Area.Full && _targetArea == Area.Full)
        {
            var lastColumnFormat = _source.Internals.ColumnsCollection.GetFormat(XLHelper.MaxColumnNumber) ?? _source.GetFormat();
            var sheetFormat = _target.Workbook.Styles.GetRegisteredCellFormat(lastColumnFormat);
            if (!HasSameLook(sheetFormat, _target.GetFormat()))
                _target.FormatValue = sheetFormat;
        }

        // A copy of full rows can change the format of the row. Then the cells beside the copy keep their format.
        var canSetRows = _sourceArea.Width == XLHelper.MaxColumnNumber;
        var segments = GetSegments(canSetRows);
        if (_sourceArea.Height == XLHelper.MaxRowNumber && _targetArea.Height > _targetArea.TopRow - 1)
            CopyToColumns(segments, canSetRows);

        var rowCopy = new RowCopy(_target, segments, canSetRows);
        var rowsWithFormat = GetRowsWithFormat();
        foreach (var rowNumber in rowsWithFormat)
            rowCopy.CopyTo(rowNumber, GetRowFormat(_source, rowNumber - _targetArea.TopRow + _sourceArea.TopRow));

        if (segments.All(segment => HasSameLook(segment.Copied, segment.Column)))
            return;

        for (var rowNumber = _targetArea.TopRow; rowNumber <= _targetArea.BottomRow; ++rowNumber)
        {
            if (!rowsWithFormat.Contains(rowNumber))
                rowCopy.CopyTo(rowNumber, null);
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
    private void CopyToColumns(List<Segment> segments, bool canSetRows)
    {
        var segmentsAbove = new List<Segment>(segments.Count);
        for (var i = 0; i < segments.Count; ++i)
        {
            var segment = segments[i];
            var copiedFormat = segment.Copied;
            if (copiedFormat is null || HasSameLook(copiedFormat, segment.Column))
            {
                segmentsAbove.Add(segment with { Copied = segment.Column });
                continue;
            }

            SetColumnFormat(segment, copiedFormat);
            segmentsAbove.Add(segment with { Copied = segment.Column, Column = copiedFormat });
            segments[i] = segment with { Column = copiedFormat };
        }

        // The rows above the copy keep their visible format.
        var rowCopy = new RowCopy(_target, segmentsAbove, canSetRows);
        for (var rowNumber = XLHelper.MinRowNumber; rowNumber < _targetArea.TopRow; ++rowNumber)
        {
            if (GetRowFormat(_target, rowNumber) is null)
                rowCopy.CopyTo(rowNumber, null);
        }
    }

    private void SetColumnFormat(Segment segment, XLCellFormatValue format)
    {
        var columns = _target.Internals.ColumnsCollection;
        var lastColumn = segment.LastColumn;
        if (lastColumn == XLHelper.MaxColumnNumber)
        {
            // One object has the format of all last columns. An object for each column would give each new row a cell in
            // each of these columns.
            var tail = columns.Tail ??= new XLColumnTail(segment.FirstColumn, _target.ColumnWidth);

            // The columns of the tail before the segment keep the format of the tail.
            for (var column = tail.FirstColumn; column < segment.FirstColumn; ++column)
                _target.Column(column, false);

            tail.FirstColumn = Math.Max(tail.FirstColumn, segment.FirstColumn);
            tail.FormatValue = format;
            foreach (var (columnNumber, column) in columns)
            {
                if (columnNumber >= tail.FirstColumn)
                    column.FormatValue = format;
            }

            // The columns of the segment before the tail keep their width.
            lastColumn = tail.FirstColumn - 1;
        }

        for (var column = segment.FirstColumn; column <= lastColumn; ++column)
            _target.Column(column, false).FormatValue = format;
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

    private static XLCellFormatValue? GetRowFormat(XLWorksheet sheet, int rowNumber)
    {
        return sheet.Internals.RowsCollection.TryGetValue(rowNumber, out var row) ? row.FormatValue : null;
    }

    /// <summary>
    /// Does an empty cell look the same with the two formats? The method ignores the cell style, because two workbooks have
    /// different cell styles. It also ignores the pivot button and the custom format. A loaded file can have equal components with different instances.
    /// </summary>
    private static bool HasSameLook(XLCellFormatValue? lhs, XLCellFormatValue rhs)
    {
        if (lhs is null || ReferenceEquals(lhs, rhs))
            return true;

        return lhs.NumberFormat.Equals(rhs.NumberFormat) &&
               lhs.Alignment.Equals(rhs.Alignment) &&
               lhs.Protection.Equals(rhs.Protection) &&
               lhs.Font.Equals(rhs.Font) &&
               lhs.Fill.Equals(rhs.Fill) &&
               lhs.Border.Equals(rhs.Border) &&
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

    /// <summary>
    /// The copy to rows of the target. Rows with the same formats need the same change, so calculate it only one time.
    /// </summary>
    private sealed class RowCopy
    {
        private readonly XLWorksheet _target;
        private readonly List<Segment> _segments;
        private readonly bool _canSetRows;
        private readonly Dictionary<(XLCellFormatValue? Source, XLCellFormatValue? Old), RowChange> _changes = new();

        /// <param name="target">The sheet of the copy.</param>
        /// <param name="segments">The columns of the target.</param>
        /// <param name="canSetRows">Can the copy change the format of a row? Then the segments have all columns.</param>
        internal RowCopy(XLWorksheet target, List<Segment> segments, bool canSetRows)
        {
            _target = target;
            _segments = segments;
            _canSetRows = canSetRows;
        }

        internal void CopyTo(int rowNumber, XLCellFormatValue? sourceRowFormat)
        {
            var oldRowFormat = GetRowFormat(_target, rowNumber);
            if (!_changes.TryGetValue((sourceRowFormat, oldRowFormat), out var change))
            {
                change = GetChange(sourceRowFormat, oldRowFormat);
                _changes.Add((sourceRowFormat, oldRowFormat), change);
            }

            if (!ReferenceEquals(change.RowFormat, oldRowFormat))
                _target.Row(rowNumber, false).FormatValue = change.RowFormat;

            var formatSlice = _target.Internals.CellsCollection.FormatSlice;
            foreach (var (firstColumn, lastColumn, format) in change.Cells)
            {
                for (var column = firstColumn; column <= lastColumn; ++column)
                {
                    // The copy of the used cells already set the format of a used cell.
                    var point = new Point(rowNumber, column);
                    if (formatSlice.GetFormat(point) is null)
                        formatSlice.Set(point, format);
                }
            }
        }

        private RowChange GetChange(XLCellFormatValue? sourceRowFormat, XLCellFormatValue? oldRowFormat)
        {
            var copiedRowFormat = sourceRowFormat is null ? null : _target.Workbook.Styles.GetRegisteredCellFormat(sourceRowFormat);
            var visibleFormats = _segments.ConvertAll(segment => segment.Copied is null
                ? oldRowFormat ?? segment.Column
                : copiedRowFormat ?? segment.Copied);

            var newRowFormat = _canSetRows ? GetRowFormatWithFewestCells(visibleFormats, oldRowFormat) : oldRowFormat;
            var cells = new List<(int FirstColumn, int LastColumn, XLCellFormatValue Format)>();
            for (var i = 0; i < _segments.Count; ++i)
            {
                if (!HasSameLook(visibleFormats[i], newRowFormat ?? _segments[i].Column))
                    cells.Add((_segments[i].FirstColumn, _segments[i].LastColumn, visibleFormats[i]));
            }

            return new RowChange(newRowFormat, cells);
        }

        private XLCellFormatValue? GetRowFormatWithFewestCells(List<XLCellFormatValue> visibleFormats, XLCellFormatValue? oldRowFormat)
        {
            var bestFormat = oldRowFormat;
            var fewestCells = CountCells(oldRowFormat);
            foreach (var rowFormat in visibleFormats.Distinct().Prepend(null))
            {
                if (fewestCells == 0)
                    break;

                var cells = CountCells(rowFormat);
                if (cells < fewestCells)
                    (bestFormat, fewestCells) = (rowFormat, cells);
            }

            return bestFormat;

            int CountCells(XLCellFormatValue? rowFormat)
            {
                var count = 0;
                for (var i = 0; i < _segments.Count; ++i)
                {
                    if (!HasSameLook(visibleFormats[i], rowFormat ?? _segments[i].Column))
                        count += _segments[i].LastColumn - _segments[i].FirstColumn + 1;
                }

                return count;
            }
        }

        /// <summary>
        /// The change of a row.
        /// </summary>
        /// <param name="RowFormat">The new format of the row.</param>
        /// <param name="Cells">The columns that need a cell with a format.</param>
        private readonly record struct RowChange(XLCellFormatValue? RowFormat, List<(int FirstColumn, int LastColumn, XLCellFormatValue Format)> Cells);
    }
}
