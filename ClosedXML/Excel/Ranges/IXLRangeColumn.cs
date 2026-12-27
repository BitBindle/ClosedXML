using System;

namespace ClosedXML.Excel
{
    public interface IXLRangeColumn : IXLRangeBase
    {
        /// <summary>
        /// Gets the cell in the specified row.
        /// </summary>
        /// <param name="rowNumber">The cell's row.</param>
        IXLCell Cell(Int32 rowNumber);

        /// <summary>
        /// Returns the specified group of cells, separated by commas.
        /// <para>e.g. Cells("1"), Cells("1:5"), Cells("1:2,4:5")</para>
        /// </summary>
        /// <param name="cellsInColumn">The column cells to return.</param>
        new IXLCells Cells(String cellsInColumn);

        /// <summary>
        /// Returns the specified group of cells.
        /// </summary>
        /// <param name="firstRow">The first row in the group of cells to return.</param>
        /// <param name="lastRow">The last row in the group of cells to return.</param>
        IXLCells Cells(Int32 firstRow, Int32 lastRow);

        /// <summary>
        /// Inserts X number of columns to the right of this range.
        /// <para>All cells to the right of this range will be shifted X number of columns.</para>
        /// </summary>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeColumns InsertColumnsAfter(int numberOfColumns);

        /// <inheritdoc cref="InsertColumnsAfter(int)"/>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLRangeColumns InsertColumnsAfter(int numberOfColumns, Boolean expandRange);

        /// <summary>
        /// Inserts X number of columns to the left of this range.
        /// <para>This range and all cells to the right of this range will be shifted X number of columns.</para>
        /// </summary>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeColumns InsertColumnsBefore(int numberOfColumns);

        /// <inheritdoc cref="InsertColumnsBefore(int)"/>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLRangeColumns InsertColumnsBefore(int numberOfColumns, Boolean expandRange);

        /// <summary>
        /// Inserts X number of cells on top of this column.
        /// <para>This column and all cells below it will be shifted X number of rows.</para>
        /// </summary>
        /// <param name="numberOfRows">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsAbove(int numberOfRows);

        /// <inheritdoc cref="InsertCellsAbove(int)"/>
        /// <param name="numberOfRows">Number of cells to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLCells InsertCellsAbove(int numberOfRows, Boolean expandRange);

        /// <summary>
        /// Inserts X number of cells below this range.
        /// <para>All cells below this column will be shifted X number of rows.</para>
        /// </summary>
        /// <param name="numberOfRows">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsBelow(int numberOfRows);

        /// <inheritdoc cref="InsertCellsBelow(int)"/>
        /// <param name="numberOfRows">Number of cells to insert.</param>
        /// <param name="expandRange">If <c>true</c>, this range object also contains the inserted cells.</param>
        IXLCells InsertCellsBelow(int numberOfRows, Boolean expandRange);

        /// <summary>
        /// Deletes this range and shifts the cells at the right.
        /// </summary>
        /// <remarks>
        /// A moved cell keeps its visible format. A delete of a full column with a shift to the left moves the columns with their
        /// properties, for example the width.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method moves no cell. In a column of a table, an empty header cell can get
        /// the name of its field.
        /// </exception>
        void Delete();

        /// <summary>
        /// Deletes this range and shifts the surrounding cells accordingly.
        /// </summary>
        /// <remarks>
        /// A moved cell keeps its visible format. A delete of a full column with a shift to the left moves the columns with their
        /// properties, for example the width.
        /// </remarks>
        /// <param name="shiftDeleteCells">How to shift the surrounding cells.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        void Delete(XLShiftDeletedCells shiftDeleteCells);

        /// <summary>
        /// Gets this column's number in the range
        /// </summary>
        Int32 ColumnNumber();

        /// <summary>
        /// Gets this column's letter in the range
        /// </summary>
        String ColumnLetter();

        Int32 CellCount();

        IXLRangeColumn CopyTo(IXLCell target);

        IXLRangeColumn CopyTo(IXLRangeBase target);

        /// <exception cref="ArgumentException">
        /// The sort puts a row into the header row of a table, and two columns of the table then have the same name.
        /// </exception>
        IXLRangeColumn Sort(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true);

        IXLRangeColumn Column(Int32 start, Int32 end);

        IXLRangeColumn Column(IXLCell start, IXLCell end);

        IXLRangeColumns Columns(String columns);

        IXLRangeColumn ColumnLeft();

        IXLRangeColumn ColumnLeft(Int32 step);

        IXLRangeColumn ColumnRight();

        IXLRangeColumn ColumnRight(Int32 step);

        IXLColumn WorksheetColumn();

        /// <summary>
        /// Adjust the width of the worksheet column to the contents of the cells in this range column.
        /// The <c>startRow</c> and <c>endRow</c> parameters are row numbers of the worksheet.
        /// A missing start or end row is the first or last row of the range.
        /// </summary>
        IXLRangeColumn AdjustToContents();

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeColumn AdjustToContents(Int32 startRow);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeColumn AdjustToContents(Int32 startRow, Int32 endRow);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeColumn AdjustToContents(Double minWidth, Double maxWidth);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeColumn AdjustToContents(Int32 startRow, Double minWidth, Double maxWidth);

        /// <inheritdoc cref="AdjustToContents()"/>
        IXLRangeColumn AdjustToContents(Int32 startRow, Int32 endRow, Double minWidth, Double maxWidth);

        IXLTable AsTable();

        IXLTable AsTable(String name);

        IXLTable CreateTable();

        /// <inheritdoc cref="IXLRange.CreateTable(String)"/>
        IXLTable CreateTable(String name);

        /// <summary>
        /// Clears the contents of this column.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        new IXLRangeColumn Clear(XLClearOptions clearOptions = XLClearOptions.All);

        IXLRangeColumn? ColumnUsed(XLCellsUsedOptions options = XLCellsUsedOptions.AllContents);
    }
}
