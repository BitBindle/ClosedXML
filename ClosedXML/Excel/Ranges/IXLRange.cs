using System;

namespace ClosedXML.Excel
{
    public enum XLShiftDeletedCells { ShiftCellsUp, ShiftCellsLeft }

    /// <summary>
    /// A behavior of extra outside cells for transpose operation. The option
    /// is meaningful only for transposition of non-squared ranges, because
    /// squared ranges can always be transposed without effecting outside cells. 
    /// </summary>
    public enum XLTransposeOptions
    {
        /// <summary>
        /// Shift cells of the smaller side to its direction so
        /// there is a space to transpose other side (e.g. if A1:C5
        /// range is transposed, move D1:XFD5 are moved 2 columns
        /// to the right).
        /// </summary>
        MoveCells,

        /// <summary>
        /// Data of the cells are replaced by the transposed cells.
        /// </summary>
        ReplaceCells
    }

    public enum XLSearchContents { Values, Formulas, ValuesAndFormulas }

    public interface IXLRange : IXLRangeBase
    {
        /// <summary>
        /// Gets the cell at the specified row and column.
        /// <para>The cell address is relative to the parent range.</para>
        /// </summary>
        /// <param name="row">The cell's row.</param>
        /// <param name="column">The cell's column.</param>
        IXLCell Cell(int row, int column);

        /// <summary>Gets the cell at the specified address.</summary>
        /// <para>The cell address is relative to the parent range.</para>
        /// <param name="cellAddressInRange">The cell address in the parent range.</param>
        /// <exception cref="ArgumentException">The address is not an A1 address or a defined name.</exception>
        IXLCell Cell(string cellAddressInRange);

        /// <summary>
        /// Gets the cell at the specified row and column.
        /// <para>The cell address is relative to the parent range.</para>
        /// </summary>
        /// <param name="row">The cell's row.</param>
        /// <param name="column">The cell's column.</param>
        IXLCell Cell(int row, string column);

        /// <summary>Gets the cell at the specified address.</summary>
        /// <para>The cell address is relative to the parent range.</para>
        /// <param name="cellAddressInRange">The cell address in the parent range.</param>
        IXLCell Cell(IXLAddress cellAddressInRange);

        /// <summary>
        /// Gets the specified column of the range.
        /// </summary>
        /// <param name="columnNumber">1-based column number relative to the first column of this range.</param>
        /// <returns>The relevant column</returns>
        IXLRangeColumn Column(int columnNumber);

        /// <summary>
        /// Gets the specified column of the range.
        /// </summary>
        /// <param name="columnLetter">Column letter.</param>
        IXLRangeColumn Column(string columnLetter);

        /// <summary>
        /// Gets the first column of the range.
        /// </summary>
        IXLRangeColumn FirstColumn();

        /// <summary>
        /// Gets the first column of the range that matches the predicate.
        /// </summary>
        /// <param name="predicate">The predicate to choose columns.</param>
        /// <returns>The column, or <c>null</c> if no column matches the predicate.</returns>
        IXLRangeColumn? FirstColumn(Func<IXLRangeColumn, Boolean> predicate);

        /// <summary>
        /// Gets the first non-empty column of the range that contains a cell with a value.
        /// </summary>
        /// <param name="options">The options to determine whether a cell is used.</param>
        /// <param name="predicate">The predicate to choose cells.</param>
        IXLRangeColumn? FirstColumnUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate = null);

        IXLRangeColumn? FirstColumnUsed(Func<IXLRangeColumn, Boolean>? predicate = null);

        /// <summary>
        /// Gets the last column of the range.
        /// </summary>
        IXLRangeColumn LastColumn();

        /// <summary>
        /// Gets the last column of the range that matches the predicate.
        /// </summary>
        /// <param name="predicate">The predicate to choose columns.</param>
        /// <returns>The column, or <c>null</c> if no column matches the predicate.</returns>
        IXLRangeColumn? LastColumn(Func<IXLRangeColumn, Boolean> predicate);

        /// <summary>
        /// Gets the last non-empty column of the range that contains a cell with a value.
        /// </summary>
        /// <param name="options">The options to determine whether a cell is used.</param>
        /// <param name="predicate">The predicate to choose cells.</param>
        IXLRangeColumn? LastColumnUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate = null);

        IXLRangeColumn? LastColumnUsed(Func<IXLRangeColumn, Boolean>? predicate = null);

        /// <summary>
        /// Gets a collection of all columns in this range.
        /// </summary>
        IXLRangeColumns Columns(Func<IXLRangeColumn, Boolean>? predicate = null);

        /// <summary>
        /// Gets a collection of the specified columns in this range.
        /// </summary>
        /// <param name="firstColumn">The first column to return. 1-based column number relative to the first column of this range.</param>
        /// <param name="lastColumn">The last column to return. 1-based column number relative to the first column of this range.</param>
        IXLRangeColumns Columns(int firstColumn, int lastColumn);

        /// <summary>
        /// Gets a collection of the specified columns in this range.
        /// </summary>
        /// <param name="firstColumn">The first column to return.</param>
        /// <param name="lastColumn">The last column to return.</param>
        /// <returns>The relevant columns</returns>
        IXLRangeColumns Columns(string firstColumn, string lastColumn);

        /// <summary>
        /// Gets a collection of the specified columns in this range, separated by commas.
        /// <para>e.g. Columns("G:H"), Columns("10:11,13:14"), Columns("P:Q,S:T"), Columns("V")</para>
        /// </summary>
        /// <param name="columns">The columns to return.</param>
        IXLRangeColumns Columns(string columns);

        /// <summary>
        /// Returns the first row that matches the given predicate
        /// </summary>
        IXLRangeColumn? FindColumn(Func<IXLRangeColumn, Boolean> predicate);

        /// <summary>
        /// Returns the first row that matches the given predicate
        /// </summary>
        IXLRangeRow? FindRow(Func<IXLRangeRow, Boolean> predicate);

        /// <summary>
        /// Gets the first row of the range.
        /// </summary>
        IXLRangeRow FirstRow();

        /// <summary>
        /// Gets the first row of the range that matches the predicate.
        /// </summary>
        /// <param name="predicate">The predicate to choose rows.</param>
        /// <returns>The row, or <c>null</c> if no row matches the predicate.</returns>
        IXLRangeRow? FirstRow(Func<IXLRangeRow, Boolean> predicate);

        /// <summary>
        /// Gets the first non-empty row of the range that contains a cell with a value.
        /// </summary>
        /// <param name="options">The options to determine whether a cell is used.</param>
        /// <param name="predicate">The predicate to choose cells.</param>
        IXLRangeRow? FirstRowUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate = null);

        IXLRangeRow? FirstRowUsed(Func<IXLRangeRow, Boolean>? predicate = null);

        /// <summary>
        /// Gets the last row of the range.
        /// </summary>
        IXLRangeRow LastRow();

        /// <summary>
        /// Gets the last row of the range that matches the predicate.
        /// </summary>
        /// <param name="predicate">The predicate to choose rows.</param>
        /// <returns>The row, or <c>null</c> if no row matches the predicate.</returns>
        IXLRangeRow? LastRow(Func<IXLRangeRow, Boolean> predicate);

        /// <summary>
        /// Gets the last non-empty row of the range that contains a cell with a value.
        /// </summary>
        /// <param name="options">The options to determine whether a cell is used.</param>
        /// <param name="predicate">The predicate to choose cells.</param>
        IXLRangeRow? LastRowUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate = null);

        IXLRangeRow? LastRowUsed(Func<IXLRangeRow, Boolean>? predicate = null);

        /// <summary>
        /// Gets the specified row of the range.
        /// </summary>
        /// <param name="row">1-based row number relative to the first row of this range.</param>
        /// <returns>The relevant row</returns>
        IXLRangeRow Row(int row);

        IXLRangeRows Rows(Func<IXLRangeRow, Boolean>? predicate = null);

        /// <summary>
        /// Gets a collection of the specified rows in this range.
        /// </summary>
        /// <param name="firstRow">The first row to return. 1-based row number relative to the first row of this range.</param>
        /// <param name="lastRow">The last row to return. 1-based row number relative to the first row of this range.</param>
        IXLRangeRows Rows(int firstRow, int lastRow);

        /// <summary>
        /// Gets a collection of the specified rows in this range, separated by commas.
        /// <para>e.g. Rows("4:5"), Rows("7:8,10:11"), Rows("13")</para>
        /// </summary>
        /// <param name="rows">The rows to return.</param>
        IXLRangeRows Rows(string rows);

        /// <summary>
        /// Returns the specified range.
        /// </summary>
        /// <param name="rangeAddress">The range boundaries.</param>
        IXLRange Range(IXLRangeAddress rangeAddress);

        /// <summary>Returns the specified range.</summary>
        /// <para>e.g. Range("A1"), Range("A1:C2")</para>
        /// <param name="rangeAddress">The range boundaries.</param>
        /// <exception cref="ArgumentException">The address is not an A1 address or a defined name.</exception>
        IXLRange Range(string rangeAddress);

        /// <summary>Returns the specified range.</summary>
        /// <param name="firstCell">The first cell in the range.</param>
        /// <param name="lastCell"> The last cell in the range.</param>
        IXLRange Range(IXLCell firstCell, IXLCell lastCell);

        /// <summary>Returns the specified range.</summary>
        /// <param name="firstCellAddress">The first cell address in the range.</param>
        /// <param name="lastCellAddress"> The last cell address in the range.</param>
        IXLRange Range(string firstCellAddress, string lastCellAddress);

        /// <summary>Returns the specified range.</summary>
        /// <param name="firstCellAddress">The first cell address in the range.</param>
        /// <param name="lastCellAddress"> The last cell address in the range.</param>
        IXLRange Range(IXLAddress firstCellAddress, IXLAddress lastCellAddress);

        /// <summary>Returns a collection of ranges, separated by commas.</summary>
        /// <para>e.g. Ranges("A1"), Ranges("A1:C2"), Ranges("A1:B2,D1:D4")</para>
        /// <param name="ranges">The ranges to return.</param>
        IXLRanges Ranges(string ranges);

        /// <summary>Returns the specified range.</summary>
        /// <param name="firstCellRow">   The first cell's row of the range to return.</param>
        /// <param name="firstCellColumn">The first cell's column of the range to return.</param>
        /// <param name="lastCellRow">    The last cell's row of the range to return.</param>
        /// <param name="lastCellColumn"> The last cell's column of the range to return.</param>
        /// <returns>.</returns>
        IXLRange Range(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn);

        /// <summary>Gets the number of rows in this range.</summary>
        int RowCount();

        /// <summary>Gets the number of columns in this range.</summary>
        int ColumnCount();

        /// <summary>
        /// Inserts X number of columns to the right of this range.
        /// <para>All cells to the right of this range will be shifted X number of columns.</para>
        /// </summary>
        /// <remarks>
        /// A new cell gets the visible format of the cell to the left of it. A moved cell keeps its visible format. An insert through
        /// a range of full columns moves the columns with their properties.
        /// </remarks>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeColumns InsertColumnsAfter(int numberOfColumns);

        /// <summary>
        /// Inserts X number of columns to the right of this range.
        /// </summary>
        /// <remarks>The formats are the same as for <see cref="InsertColumnsAfter(int)"/>.</remarks>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <param name="expandRange">
        /// If <c>true</c>, this range object also contains the inserted columns. The parts of the sheet with the same area,
        /// for example a merged range or a print area, do not get larger.
        /// </param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeColumns InsertColumnsAfter(int numberOfColumns, Boolean expandRange);

        /// <summary>
        /// Inserts X number of columns to the left of this range.
        /// <para>This range and all cells to the right of this range will be shifted X number of columns.</para>
        /// </summary>
        /// <remarks>
        /// A new cell gets the visible format of the cell to the left of it. A moved cell keeps its visible format. An insert through
        /// a range of full columns moves the columns with their properties. For a different range, a new
        /// cell in the first column of the sheet has the default format of the workbook.
        /// </remarks>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeColumns InsertColumnsBefore(int numberOfColumns);

        /// <summary>
        /// Inserts X number of columns to the left of this range.
        /// </summary>
        /// <remarks>The formats are the same as for <see cref="InsertColumnsBefore(int)"/>.</remarks>
        /// <param name="numberOfColumns">Number of columns to insert.</param>
        /// <param name="expandRange">
        /// If <c>true</c>, this range object also contains the inserted columns. The parts of the sheet with the same area,
        /// for example a merged range or a print area, do not get larger.
        /// </param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeColumns InsertColumnsBefore(int numberOfColumns, Boolean expandRange);

        /// <summary>
        /// Inserts X number of rows on top of this range.
        /// <para>This range and all cells below this range will be shifted X number of rows.</para>
        /// </summary>
        /// <remarks>
        /// A new cell gets the visible format of the cell above it. A moved cell keeps its visible format. An insert through
        /// a range of full rows moves the rows with their properties. For a different range, a new
        /// cell in the first row of the sheet has the default format of the workbook.
        /// </remarks>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeRows InsertRowsAbove(int numberOfRows);

        /// <summary>
        /// Inserts X number of rows on top of this range.
        /// </summary>
        /// <remarks>The formats are the same as for <see cref="InsertRowsAbove(int)"/>.</remarks>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <param name="expandRange">
        /// If <c>true</c>, this range object also contains the inserted rows. The parts of the sheet with the same area,
        /// for example a merged range or a print area, do not get larger.
        /// </param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeRows InsertRowsAbove(int numberOfRows, Boolean expandRange);

        /// <summary>
        /// Inserts X number of rows below this range.
        /// <para>All cells below this range will be shifted X number of rows.</para>
        /// </summary>
        /// <remarks>
        /// A new cell gets the visible format of the cell above it. A moved cell keeps its visible format. An insert through
        /// a range of full rows moves the rows with their properties.
        /// </remarks>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeRows InsertRowsBelow(int numberOfRows);

        /// <summary>
        /// Inserts X number of rows below this range.
        /// </summary>
        /// <remarks>The formats are the same as for <see cref="InsertRowsBelow(int)"/>.</remarks>
        /// <param name="numberOfRows">Number of rows to insert.</param>
        /// <param name="expandRange">
        /// If <c>true</c>, this range object also contains the inserted rows. The parts of the sheet with the same area,
        /// for example a merged range or a print area, do not get larger.
        /// </param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLRangeRows InsertRowsBelow(int numberOfRows, Boolean expandRange);

        /// <summary>
        /// Deletes this range and shifts the surrounding cells accordingly.
        /// </summary>
        /// <remarks>
        /// A moved cell keeps its visible format. A delete of full rows with a shift up moves the rows with their properties,
        /// for example the height. A delete of full columns with a shift to the left does the same for the columns.
        /// </remarks>
        /// <param name="shiftDeleteCells">How to shift the surrounding cells.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would delete the header row of
        /// a table, but not the full table. Or it would put a table on cells of a different table or of the autofilter of the
        /// sheet. The method does not change the sheet.
        /// </exception>
        void Delete(XLShiftDeletedCells shiftDeleteCells);

        /// <summary>
        /// Transposes the contents and styles of all cells in this range.
        /// </summary>
        /// <remarks>
        /// If the method moves a text to the header row of a table, the field of the column gets this name.
        /// </remarks>
        /// <param name="transposeOption">How to handle the surrounding cells when transposing the range.</param>
        /// <exception cref="ArgumentException">Two fields of a table would get the same name. The method does not change the sheet.</exception>
        /// <exception cref="InvalidOperationException">
        /// The method would move a table over a different table or over the autofilter of the sheet. Or it would move an array
        /// formula or a data table with more than one cell into a table. Or a table would lose its last data row. Or the method would
        /// move only some cells of a table. Or it would delete the header row of a table, but not the full table. Or the range has
        /// cells of an array formula. The method does not change the sheet.
        /// </exception>
        void Transpose(XLTransposeOptions transposeOption);

        /// <summary>
        /// Use this range as a table, but do not add it to the Tables list
        /// </summary>
        /// <remarks>
        /// NOTES:<br/>
        ///     The AsTable method will use the first row of the range as a header row.<br/>
        ///     If this range contains only one row, then an empty data row will be inserted into the returned table.<br/>
        ///     The table does not see a write of a cell in its header row. Set <see cref="IXLTableField.Name"/> instead.<br/>
        ///     The workbook does not reserve the name of the table. Before <see cref="IXLTables.Add(IXLTable)"/>, set a name that no
        ///     table of the workbook has.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// The range overlaps a table of the sheet, also its blank cells, or the autofilter of the sheet.
        /// A range with one row gets a data row. This new row would put a table on cells of a different table or of the
        /// autofilter of the sheet. Or it would move only some cells of a different table.
        /// </exception>
        IXLTable AsTable();

        /// <summary>
        /// Use this range as a table with the passed name, but do not add it to the Tables list
        /// </summary>
        /// <param name="name">Table name to be used. A table on a different sheet can have the same name.</param>
        /// <remarks>
        /// NOTES:<br/>
        ///     The AsTable method will use the first row of the range as a header row.<br/>
        ///     If this range contains only one row, then an empty data row will be inserted into the returned table.<br/>
        ///     The table does not see a write of a cell in its header row. Set <see cref="IXLTableField.Name"/> instead.<br/>
        ///     The workbook does not reserve the name of the table. Before <see cref="IXLTables.Add(IXLTable)"/>, set a name that no
        ///     table of the workbook has.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// Excel does not accept the name, or a table of the sheet has the name. The method then does not change the workbook.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The range overlaps a table of the sheet, also its blank cells, or the autofilter of the sheet.
        /// A range with one row gets a data row. This new row would put a table on cells of a different table or of the
        /// autofilter of the sheet. Or it would move only some cells of a different table.
        /// </exception>
        IXLTable AsTable(String name);

        /// <summary>
        /// Create a table from this range and add it to the tables of the sheet.
        /// </summary>
        /// <exception cref="InvalidOperationException">
        /// The range overlaps a table of the sheet, also its blank cells, or the autofilter of the sheet.
        /// A range with one row gets a data row. This new row would put a table on cells of a different table or of the
        /// autofilter of the sheet. Or it would move only some cells of a different table.
        /// </exception>
        IXLTable CreateTable();

        /// <summary>
        /// Create a table from this range and add it to the tables of the sheet.
        /// </summary>
        /// <param name="name">The name of the table. It is unique in the workbook.</param>
        /// <exception cref="ArgumentException">
        /// Excel does not accept the name, or a table of the workbook has the name. The method then does not change the workbook.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The range overlaps a table of the sheet, also its blank cells, or the autofilter of the sheet.
        /// A range with one row gets a data row. This new row would put a table on cells of a different table or of the
        /// autofilter of the sheet. Or it would move only some cells of a different table.
        /// </exception>
        IXLTable CreateTable(String name);

        IXLRange? RangeUsed();

        /// <summary>
        /// Copy this range to an area of the same size that starts at the target cell. The area can overlap this range.
        /// </summary>
        /// <remarks>
        /// The copy changes the data validation of only the target cells. It moves the relative references of a copied
        /// data validation with the cells. An empty cell of the target gets the visible format of the copied cell.
        /// The format of the copied cell can come from its row, its column or the sheet.
        /// </remarks>
        /// <param name="target">The first cell of the copy.</param>
        /// <returns>The range of the copy.</returns>
        IXLRange CopyTo(IXLCell target);

        IXLRange CopyTo(IXLRangeBase target);

        /// <summary>
        /// Rows used for sorting columns. Automatically updated each time a <see cref="SortLeftToRight(XLSortOrder, bool, bool)"/>
        /// is called.
        /// </summary>
        IXLSortElements SortRows { get; }

        /// <summary>
        /// Columns used for sorting rows. Automatically updated each time a <see cref="Sort(String, XLSortOrder, bool, bool)"/>
        /// or <see cref="Sort(Int32, XLSortOrder, bool, bool)"/>.
        /// </summary>
        /// <remarks>
        /// User can set desired sorting order here and then call <see cref="Sort()"/> method.
        /// </remarks>
        IXLSortElements SortColumns { get; }

        /// <summary>
        /// Sort rows of the range using the <see cref="SortColumns"/> (if non-empty) or by using
        /// all columns of the range in ascending order.
        /// </summary>
        /// <remarks>
        /// This method can be used fort sorting, after user specified desired sorting order
        /// in <see cref="SortColumns"/>.
        /// </remarks>
        /// <returns>This range.</returns>
        /// <exception cref="ArgumentException">
        /// The sort puts a row into the header row of a table, and two columns of the table then have the same name.
        /// </exception>
        IXLRange Sort();

        /// <summary>
        /// Sort rows of the range according to values in columns specified by <paramref name="columnsToSortBy"/>.
        /// </summary>
        /// <param name="columnsToSortBy">
        /// Columns which should be used to sort the range and their order. Columns are separated
        /// by a comma (<strong>,</strong>). The column can be specified either by column number or
        /// by column letter. Sort order is parsed case insensitive and can be <c>ASC</c> or
        /// <c>DESC</c>. The specified column is relative to the origin of the range.
        /// <para>
        /// <example><c>2 DESC, 1, C asc</c> means sort by second column of a range in descending
        /// order, then by first column of a range in <paramref name="sortOrder"/> and then by
        /// column <c>C</c> in ascending order.</example>.
        /// </para>
        /// </param>
        /// <param name="sortOrder">
        /// What should be the default sorting order or columns in <paramref name="columnsToSortBy"/>
        /// without specified sorting order.
        /// </param>
        /// <param name="matchCase">
        /// When cell value is a <see cref="XLDataType.Text"/>, should sorting be case insensitive
        /// (<c>false</c>, Excel default behavior) or case sensitive (<c>true</c>). Doesn't affect
        /// other cell value types.
        /// </param>
        /// <param name="ignoreBlanks">
        /// When <c>true</c> (recommended, matches Excel behavior), blank cell values are always
        /// sorted at the end regardless of sorting order. When <c>false</c>, blank values are
        /// considered empty strings and are sorted among other cell values with a type
        /// <see cref="XLDataType.Text"/>.
        /// </param>
        /// <remarks>
        /// An <see cref="IXLTable"/> sorts only its data rows. Its text has field names or column numbers, not column letters.
        /// If a field has the name <c>2</c>, the text <c>2</c> means this field. A field name can have commas. If the text has
        /// more than one meaning, the first names or numbers are as short as possible.
        /// </remarks>
        /// <returns>This range.</returns>
        /// <exception cref="ArgumentException">
        /// The sort puts a row into the header row of a table, and two columns of the table then have the same name.
        /// </exception>
        IXLRange Sort(String columnsToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true);

        /// <summary>
        /// Sort rows of the range according to values in <paramref name="columnToSortBy"/> column.
        /// </summary>
        /// <param name="columnToSortBy">Column number that will be used to sort the range rows.</param>
        /// <param name="sortOrder">Sorting order used by <paramref name="columnToSortBy"/>.</param>
        /// <param name="matchCase"><inheritdoc cref="Sort(String, XLSortOrder, bool, bool)"/></param>
        /// <param name="ignoreBlanks"><inheritdoc cref="Sort(String, XLSortOrder, bool, bool)"/></param>
        /// <returns>This range.</returns>
        /// <exception cref="ArgumentException">
        /// The sort puts a row into the header row of a table, and two columns of the table then have the same name.
        /// </exception>
        IXLRange Sort(Int32 columnToSortBy, XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true);

        /// <summary>
        /// Sort columns in a range. The sorting is done using the values in each column of the range.
        /// </summary>
        /// <remarks>
        /// The sort compares the values of all rows of the range, from the first row to the last row. It calculates the
        /// formulas of the range first, if they need it.
        /// </remarks>
        /// <param name="sortOrder">In what order should columns be sorted</param>
        /// <param name="matchCase"><inheritdoc cref="Sort(String, XLSortOrder, bool, bool)"/></param>
        /// <param name="ignoreBlanks"><inheritdoc cref="Sort(String, XLSortOrder, bool, bool)"/></param>
        /// <returns>This range.</returns>
        IXLRange SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true);

        /// <summary>
        /// Clears the contents of this range.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        new IXLRange Clear(XLClearOptions clearOptions = XLClearOptions.All);

        /// <summary>
        /// Get all used rows of this range.
        /// </summary>
        /// <param name="options">The parts of a cell that make it a used cell.</param>
        /// <param name="predicate">If it is not <c>null</c>, get only the rows that satisfy it.</param>
        IXLRangeRows RowsUsed(XLCellsUsedOptions options, Func<IXLRangeRow, Boolean>? predicate = null);

        IXLRangeRows RowsUsed(Func<IXLRangeRow, Boolean>? predicate = null);

        /// <summary>
        /// Get all used columns of this range.
        /// </summary>
        /// <param name="options">The parts of a cell that make it a used cell.</param>
        /// <param name="predicate">If it is not <c>null</c>, get only the columns that satisfy it.</param>
        IXLRangeColumns ColumnsUsed(XLCellsUsedOptions options, Func<IXLRangeColumn, Boolean>? predicate = null);

        IXLRangeColumns ColumnsUsed(Func<IXLRangeColumn, Boolean>? predicate = null);
    }
}
