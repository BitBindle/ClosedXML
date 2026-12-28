using System;

namespace ClosedXML.Excel
{
    public interface IXLRangeRow : IXLRangeBase
    {
        /// <summary>
        /// Gets the cell in the specified column.
        /// </summary>
        /// <param name="columnNumber">The cell's column.</param>
        IXLCell Cell(Int32 columnNumber);

        /// <summary>
        /// Gets the cell in the specified column.
        /// </summary>
        /// <param name="columnLetter">The cell's column.</param>
        IXLCell Cell(String columnLetter);

        /// <summary>
        /// Returns the specified group of cells, separated by commas.
        /// <para>e.g. Cells("1"), Cells("1:5"), Cells("1:2,4:5")</para>
        /// </summary>
        /// <param name="cellsInRow">The row's cells to return.</param>
        new IXLCells Cells(String cellsInRow);

        /// <summary>
        /// Returns the specified group of cells.
        /// </summary>
        /// <param name="firstColumn">The first column in the group of cells to return.</param>
        /// <param name="lastColumn">The last column in the group of cells to return.</param>
        IXLCells Cells(Int32 firstColumn, Int32 lastColumn);

        /// <summary>
        /// Returns the specified group of cells.
        /// </summary>
        /// <param name="firstColumn">The first column in the group of cells to return.</param>
        /// <param name="lastColumn">The last column in the group of cells to return.</param>
        IXLCells Cells(String firstColumn, String lastColumn);

        /// <summary>
        /// Inserts X number of cells to the right of this row.
        /// <para>All cells to the right of this row will be shifted X number of columns.</para>
        /// </summary>
        /// <param name="numberOfColumns">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsAfter(int numberOfColumns);

        /// <inheritdoc cref="InsertCellsAfter(int)"/>
        /// <param name="numberOfColumns">Number of cells to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLCells InsertCellsAfter(int numberOfColumns, Boolean expandRange);

        /// <summary>
        /// Inserts X number of cells to the left of this row.
        /// <para>This row and all cells to the right of it will be shifted X number of columns.</para>
        /// </summary>
        /// <param name="numberOfColumns">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsBefore(int numberOfColumns);

        /// <inheritdoc cref="InsertCellsBefore(int)"/>
        /// <param name="numberOfColumns">Number of cells to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLCells InsertCellsBefore(int numberOfColumns, Boolean expandRange);

        /// <summary>
        /// Inserts X number of rows on top of this row.
        /// <para>This row and all cells below it will be shifted X number of rows.</para>
        /// </summary>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeRows InsertRowsAbove(int numberOfRows);

        /// <inheritdoc cref="InsertRowsAbove(int)"/>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLRangeRows InsertRowsAbove(int numberOfRows, Boolean expandRange);

        /// <summary>
        /// Inserts X number of rows below this row.
        /// <para>All cells below this row will be shifted X number of rows.</para>
        /// </summary>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeRows InsertRowsBelow(int numberOfRows);

        /// <inheritdoc cref="InsertRowsBelow(int)"/>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLRangeRows InsertRowsBelow(int numberOfRows, Boolean expandRange);

        /// <summary>
        /// Deletes this range and shifts the cells below.
        /// </summary>
        /// <remarks>
        /// A moved cell keeps its visible format. A delete of a full row with a shift up moves the rows with their properties,
        /// for example the height.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would delete the header row of
        /// a table, but not the full table. Or it would put a table on cells of a different table or of the autofilter of the
        /// sheet. The method does not change the sheet.
        /// </exception>
        void Delete();

        /// <summary>
        /// Deletes this range and shifts the surrounding cells accordingly.
        /// </summary>
        /// <remarks>
        /// A moved cell keeps its visible format. A delete of a full row with a shift up moves the rows with their properties,
        /// for example the height.
        /// </remarks>
        /// <param name="shiftDeleteCells">How to shift the surrounding cells.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would delete the header row of
        /// a table, but not the full table. Or it would put a table on cells of a different table or of the autofilter of the
        /// sheet. The method does not change the sheet.
        /// </exception>
        void Delete(XLShiftDeletedCells shiftDeleteCells);

        /// <summary>
        /// Gets this row's number in the range
        /// </summary>
        Int32 RowNumber();

        Int32 CellCount();

        IXLRangeRow CopyTo(IXLCell target);

        IXLRangeRow CopyTo(IXLRangeBase target);

        IXLRangeRow Sort();

        IXLRangeRow SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true);

        IXLRangeRow Row(Int32 start, Int32 end);

        IXLRangeRow Row(IXLCell start, IXLCell end);

        IXLRangeRows Rows(String rows);

        IXLRangeRow RowAbove();

        IXLRangeRow RowAbove(Int32 step);

        IXLRangeRow RowBelow();

        IXLRangeRow RowBelow(Int32 step);

        IXLRow WorksheetRow();

        /// <summary>
        /// Adjust the height of the worksheet row to the contents of the cells in this range row.
        /// The <c>startColumn</c> and <c>endColumn</c> parameters are column numbers of the worksheet.
        /// A missing start or end column is the first or last column of the range.
        /// </summary>
        IXLRangeRow AdjustToContents();

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeRow AdjustToContents(Int32 startColumn);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeRow AdjustToContents(Int32 startColumn, Int32 endColumn);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeRow AdjustToContents(Double minHeight, Double maxHeight);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeRow AdjustToContents(Int32 startColumn, Double minHeight, Double maxHeight);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeRow AdjustToContents(Int32 startColumn, Int32 endColumn, Double minHeight, Double maxHeight);

        /// <summary>
        /// Clears the contents of this row.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        new IXLRangeRow Clear(XLClearOptions clearOptions = XLClearOptions.All);

        IXLRangeRow? RowUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents);
    }
}
