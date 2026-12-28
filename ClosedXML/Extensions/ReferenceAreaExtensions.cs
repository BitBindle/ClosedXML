using System;
using ClosedXML.Excel;
using ClosedXML.Parser;

namespace ClosedXML.Extensions
{
    /// <summary>
    /// Extensions method for <see cref="ReferenceArea"/>.
    /// </summary>
    internal static class ReferenceAreaExtensions
    {
        /// <summary>
        /// Is reference a row span (e.g. $3:7).
        /// </summary>
        public static bool IsRowSpan(this ReferenceArea reference)
        {
            return reference.First.ColumnType == ReferenceAxisType.None &&
                   reference.Second.ColumnType == ReferenceAxisType.None;
        }

        /// <summary>
        /// Is reference a column span (e.g. $B:G).
        /// </summary>
        public static bool IsColumnSpan(this ReferenceArea reference)
        {
            return reference.First.RowType == ReferenceAxisType.None &&
                   reference.Second.RowType == ReferenceAxisType.None;
        }

        /// <summary>
        /// Convert area to an absolute sheet range (regardless if the area is A1 or R1C1).
        /// </summary>
        /// <param name="area">Area to convert</param>
        /// <param name="anchor">An anchor address that is the center of R1C1 relative address.</param>
        /// <returns>Converted absolute range.</returns>
        public static Area ToArea(this ReferenceArea area, Point anchor)
        {
            return area.First.IsA1
                ? ToAreaFromA1(area)
                : ToAreaFromR1C1(area, anchor);
        }

        /// <summary>
        /// Convert an R1C1 reference to an A1 reference. A reference that goes over the edge of the sheet continues at the
        /// other side.
        /// </summary>
        /// <param name="reference">The reference to convert.</param>
        /// <param name="anchor">The cell of the formula.</param>
        public static ReferenceArea ToA1(this ReferenceArea reference, Point anchor)
        {
            return new ReferenceArea(reference.First.ToA1(anchor.Row, anchor.Column), reference.Second.ToA1(anchor.Row, anchor.Column));
        }

        /// <summary>
        /// Convert an A1 reference to an R1C1 reference.
        /// </summary>
        /// <param name="reference">The reference to convert.</param>
        /// <param name="anchor">The cell of the formula.</param>
        public static ReferenceArea ToR1C1(this ReferenceArea reference, Point anchor)
        {
            return new ReferenceArea(ConvertCell(reference.First), ConvertCell(reference.Second));

            RowCol ConvertCell(RowCol cell)
            {
                var row = cell.RowType == ReferenceAxisType.Relative ? cell.RowValue - anchor.Row : cell.RowValue;
                var column = cell.ColumnType == ReferenceAxisType.Relative ? cell.ColumnValue - anchor.Column : cell.ColumnValue;
                return new RowCol(cell.RowType, row, cell.ColumnType, column, ReferenceStyle.R1C1);
            }
        }

        /// <summary>
        /// Has the reference a row or a column without <c>$</c>?
        /// </summary>
        public static bool HasRelativePosition(this ReferenceArea reference)
        {
            return IsRelative(reference.First) || IsRelative(reference.Second);

            static bool IsRelative(RowCol cell) => cell.RowType == ReferenceAxisType.Relative || cell.ColumnType == ReferenceAxisType.Relative;
        }

        /// <summary>
        /// Move the relative rows and columns of an A1 reference. A reference that goes over the edge of the sheet continues at
        /// the other side.
        /// </summary>
        public static ReferenceArea MoveRelative(this ReferenceArea reference, int rows, int columns)
        {
            return new ReferenceArea(MoveCell(reference.First), MoveCell(reference.Second));

            RowCol MoveCell(RowCol cell)
            {
                var row = cell.RowType == ReferenceAxisType.Relative ? MovePosition(cell.RowValue, rows, XLHelper.MaxRowNumber) : cell.RowValue;
                var column = cell.ColumnType == ReferenceAxisType.Relative ? MovePosition(cell.ColumnValue, columns, XLHelper.MaxColumnNumber) : cell.ColumnValue;
                return new RowCol(cell.RowType, row, cell.ColumnType, column, cell.Style);
            }

            // The position and the move are not larger than the sheet.
            static int MovePosition(int position, int move, int maxPosition)
            {
                return (position + move + maxPosition - 1) % maxPosition + 1;
            }
        }

        public static Area ToAreaFromA1(this ReferenceArea area)
        {
            if (area.Style != ReferenceStyle.A1)
                throw new ArgumentException(nameof(area));

            var (row1, row2) = GetRowsFromA1(area);
            var (col1, col2) = GetColumnsFromA1(area);
            return ToArea(row1, row2, col1, col2);
        }

        public static Area ToAreaFromR1C1(this ReferenceArea area, Point anchor)
        {
            if (area.Style != ReferenceStyle.R1C1)
                throw new ArgumentException(nameof(area));

            var (row1, row2) = GetRowsFromR1C1(area, anchor);
            var (col1, col2) = GetColumnsFromR1C1(area, anchor);
            return ToArea(row1, row2, col1, col2);
        }

        /// <summary>
        /// Is the row of the first corner after the row of the second corner, for example in <c>A3:B1</c>?
        /// </summary>
        /// <param name="area">The reference.</param>
        /// <param name="anchor">The cell of the formula. An A1 reference does not use it.</param>
        public static bool IsRowOrderReversed(this ReferenceArea area, Point anchor)
        {
            var (first, second) = area.First.IsA1 ? GetRowsFromA1(area) : GetRowsFromR1C1(area, anchor);
            return first > second;
        }

        /// <summary>
        /// Is the column of the first corner after the column of the second corner, for example in <c>B1:A3</c>?
        /// </summary>
        /// <inheritdoc cref="IsRowOrderReversed"/>
        public static bool IsColumnOrderReversed(this ReferenceArea area, Point anchor)
        {
            var (first, second) = area.First.IsA1 ? GetColumnsFromA1(area) : GetColumnsFromR1C1(area, anchor);
            return first > second;
        }

        /// <summary>
        /// Shift a reference down on an area insertion. Do not shift if it would cause splits (returns <c>false</c>).
        /// </summary>
        /// <param name="reference">Reference to shift.</param>
        /// <param name="insertedArea">An area inserted into a sheet.</param>
        /// <param name="shiftedReference">The shifted reference. Can be <c>null</c>, if the reference is shifted out of sheet.</param>
        /// <returns><c>false</c> if split, <c>true</c> when shift has a rectangular reference.</returns>
        public static bool TryInsertAndShiftDown(this ReferenceArea reference, Area insertedArea, out ReferenceArea? shiftedReference)
        {
            // Column span is never shifted
            if (reference.IsColumnSpan())
            {
                shiftedReference = reference;
                return true;
            }

            var referenceArea = reference.ToAreaFromA1();
            if (!referenceArea.TryInsertAreaAndShiftDown(insertedArea, out var shifted))
            {
                shiftedReference = null;
                return false;
            }

            // Reference was pushed out of sheet.
            if (shifted is null)
            {
                shiftedReference = null;
                return true;
            }

            shiftedReference = reference.WithArea(shifted.Value);
            return true;
        }

        /// <summary>
        /// Shift a reference to the right on an area insertion. Do not shift if it would cause splits (returns <c>false</c>).
        /// </summary>
        /// <param name="reference">Reference to shift.</param>
        /// <param name="insertedArea">An area inserted into a sheet.</param>
        /// <param name="shiftedReference">The shifted reference. Can be <c>null</c>, if the reference is shifted out of sheet.</param>
        /// <returns><c>false</c> if split, <c>true</c> when shift has a rectangular reference.</returns>
        public static bool TryInsertAndShiftRight(this ReferenceArea reference, Area insertedArea, out ReferenceArea? shiftedReference)
        {
            // Row span is never shifted
            if (reference.IsRowSpan())
            {
                shiftedReference = reference;
                return true;
            }

            var referenceArea = reference.ToAreaFromA1();
            if (!referenceArea.TryInsertAreaAndShiftRight(insertedArea, out var shifted))
            {
                shiftedReference = null;
                return false;
            }

            // Reference was pushed out of sheet.
            if (shifted is null)
            {
                shiftedReference = null;
                return true;
            }

            shiftedReference = reference.WithArea(shifted.Value);
            return true;
        }

        public static bool TryDeleteAndShiftUp(this ReferenceArea reference, Area deletedArea, out ReferenceArea? shiftedReference)
        {
            // Column span is never shifted
            if (reference.IsColumnSpan())
            {
                shiftedReference = reference;
                return true;
            }

            var referenceArea = reference.ToAreaFromA1();
            if (!referenceArea.TryDeleteAreaAndShiftUp(deletedArea, out var shifted))
            {
                shiftedReference = null;
                return false;
            }

            // Reference was pushed out of sheet.
            if (shifted is null)
            {
                shiftedReference = null;
                return true;
            }

            shiftedReference = reference.WithArea(shifted.Value);
            return true;
        }

        public static bool TryDeleteAndShiftLeft(this ReferenceArea reference, Area deletedArea, out ReferenceArea? shiftedReference)
        {
            // Row span is never shifted
            if (reference.IsRowSpan())
            {
                shiftedReference = reference;
                return true;
            }

            var referenceArea = reference.ToAreaFromA1();
            if (!referenceArea.TryDeleteAreaAndShiftLeft(deletedArea, out var shifted))
            {
                shiftedReference = null;
                return false;
            }

            // Reference was pushed out of sheet.
            if (shifted is null)
            {
                shiftedReference = null;
                return true;
            }

            shiftedReference = reference.WithArea(shifted.Value);
            return true;
        }

        /// <summary>
        /// Get an A1 reference to a different area. The reference keeps its absolute and relative axes and the order of
        /// its corners.
        /// </summary>
        public static ReferenceArea WithArea(this ReferenceArea reference, Area area)
        {
            var (firstRow, secondRow) = GetRowsFromA1(reference) is var (row1, row2) && row1 > row2
                ? (area.BottomRow, area.TopRow)
                : (area.TopRow, area.BottomRow);
            var (firstColumn, secondColumn) = GetColumnsFromA1(reference) is var (column1, column2) && column1 > column2
                ? (area.RightColumn, area.LeftColumn)
                : (area.LeftColumn, area.RightColumn);
            return new ReferenceArea(Set(reference.First, firstRow, firstColumn), Set(reference.Second, secondRow, secondColumn));
        }

        /// <summary>
        /// Shift an A1 reference by a number of rows and columns.
        /// </summary>
        public static ReferenceArea Shift(this ReferenceArea reference, int rows, int columns)
        {
            var first = Set(reference.First, reference.First.RowValue + rows, reference.First.ColumnValue + columns);
            var second = Set(reference.Second, reference.Second.RowValue + rows, reference.Second.ColumnValue + columns);
            return new ReferenceArea(first, second);
        }

        public static string GetDisplayStringA1(this ReferenceArea area, string? sheet)
        {
            var refA1 = area.GetDisplayStringA1();
            if (sheet is null)
                return refA1;

            var shouldEscape = NameUtils.ShouldQuote(sheet.AsSpan());
            var escapedSheetName = shouldEscape ? sheet.AlwaysEscapeSheetName() : sheet;
            return escapedSheetName + '!' + refA1;
        }

        private static Area ToArea(int row1, int row2, int col1, int col2)
        {
            // Points in the token `area` don't have to be in top left and bottom right corners,
            // e.g. D4:A1 or D1:A4. Normalize coordinates, so the sheet range has expected corners.
            var colStart = Math.Min(col1, col2);
            var colEnd = Math.Max(col1, col2);
            var rowStart = Math.Min(row1, row2);
            var rowEnd = Math.Max(row1, row2);
            return new Area(rowStart, colStart, rowEnd, colEnd);
        }

        private static (int First, int Second) GetRowsFromA1(ReferenceArea area)
        {
            return (A1ToPosition(area.First.RowType, area.First.RowValue, XLHelper.MinRowNumber),
                A1ToPosition(area.Second.RowType, area.Second.RowValue, XLHelper.MaxRowNumber));
        }

        private static (int First, int Second) GetColumnsFromA1(ReferenceArea area)
        {
            return (A1ToPosition(area.First.ColumnType, area.First.ColumnValue, XLHelper.MinColumnNumber),
                A1ToPosition(area.Second.ColumnType, area.Second.ColumnValue, XLHelper.MaxColumnNumber));
        }

        private static (int First, int Second) GetRowsFromR1C1(ReferenceArea area, Point anchor)
        {
            return (R1C1ToPosition(area.First.RowType, area.First.RowValue, anchor.Row, XLHelper.MinRowNumber, XLHelper.MaxRowNumber),
                R1C1ToPosition(area.Second.RowType, area.Second.RowValue, anchor.Row, XLHelper.MaxRowNumber, XLHelper.MaxRowNumber));
        }

        private static (int First, int Second) GetColumnsFromR1C1(ReferenceArea area, Point anchor)
        {
            return (R1C1ToPosition(area.First.ColumnType, area.First.ColumnValue, anchor.Column, XLHelper.MinColumnNumber, XLHelper.MaxColumnNumber),
                R1C1ToPosition(area.Second.ColumnType, area.Second.ColumnValue, anchor.Column, XLHelper.MaxColumnNumber, XLHelper.MaxColumnNumber));
        }

        private static int A1ToPosition(ReferenceAxisType axisType, int position, int defaultPosition)
        {
            return axisType switch
            {
                ReferenceAxisType.Absolute => position, // $A$1 => R1C1
                ReferenceAxisType.Relative => position, // A1 => R1C1
                ReferenceAxisType.None => defaultPosition, // Only other axis specified, e.g. A:B doesn't have row.
                _ => throw new NotSupportedException()
            };
        }

        private static int R1C1ToPosition(ReferenceAxisType axisType, int position, int anchor, int defaultPosition, int dimensionSize)
        {
            switch (axisType)
            {
                case ReferenceAxisType.Absolute: // R2C5
                    return position;

                case ReferenceAxisType.Relative: // R[2]C[5]
                    {
                        var absolutePosition = anchor + position;
                        if (absolutePosition < 1)
                            return absolutePosition + dimensionSize;

                        if (absolutePosition > dimensionSize)
                            return absolutePosition - dimensionSize;

                        return absolutePosition;
                    }

                case ReferenceAxisType.None:
                    return defaultPosition; // other axis specified, e.g. R3:R5 doesn't have row.

                default:
                    throw new NotSupportedException();
            }
        }

        private static RowCol Set(RowCol rowCol, int row, int column)
        {
            var r = rowCol.RowType != ReferenceAxisType.None ? row : rowCol.RowValue;
            var c = rowCol.ColumnType != ReferenceAxisType.None ? column : rowCol.ColumnValue;
            return new RowCol(rowCol.RowType, r, rowCol.ColumnType, c, rowCol.Style);
        }
    }
}
