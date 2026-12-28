using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;

namespace ClosedXML.Excel
{
    public interface IXLTable : IXLRange
    {
        IXLAutoFilter AutoFilter { get; }
        /// <summary>
        /// The data rows of the table, without the header row and the totals row.
        /// </summary>
        /// <value>The data range, or <c>null</c> if the table has no data rows.</value>
        IXLTableRange? DataRange { get; }
        Boolean EmphasizeFirstColumn { get; set; }
        Boolean EmphasizeLastColumn { get; set; }
        IEnumerable<IXLTableField> Fields { get; }

        /// <summary>
        /// Change the name of a table. The structured references in the formulas of the workbook get the new name. A text in a
        /// formula stays the same, for example the text of <c>INDIRECT</c>. If the sheet does not list the table object, for
        /// example after a remove of the table, no formula changes. Its totals with a function get the new name when a sheet
        /// gets the table again.
        /// </summary>
        /// <exception cref="ArgumentException">
        /// The new name breaks a name rule:
        /// <list type="bullet">
        /// <item>The name is empty or has more than 255 characters.</item>
        /// <item>The first character is not a letter, an underscore or a backslash.</item>
        /// <item>The name is "C" or "R" in upper or lower case.</item>
        /// <item>The name is "TRUE" or "FALSE" in upper or lower case.</item>
        /// <item>The name is the name of another table in the workbook. The comparison ignores the case.</item>
        /// <item>The name contains whitespace.</item>
        /// <item>After the first character, the name has a character that is not a letter, a digit, a period or an underscore.</item>
        /// <item>The name is a cell reference.</item>
        /// <item>The name is the name of a defined name.</item>
        /// </list>
        /// </exception>
        string Name { get; set; }
        Boolean ShowAutoFilter { get; set; }
        Boolean ShowColumnStripes { get; set; }

        /// <summary>
        /// Gets or sets whether the table shows the header row with the names of the fields.
        /// </summary>
        /// <remarks>
        /// The table gets its header row above the data. If the table starts in row 1, the table moves down.
        /// A loaded table can have no data row. The table then gets a data row before it hides its header row.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// <list type="bullet">
        /// <item>The new rows do not fit in the sheet, or they move a value out of it.</item>
        /// <item>The new row would put a table on cells of a different table or of the autofilter of the sheet.</item>
        /// <item>The new row would move only some cells of a different table.</item>
        /// <item>The table has only a header row after a delete of its data rows, and the header row would be hidden.</item>
        /// </list>
        /// </exception>
        Boolean ShowHeaderRow { get; set; }

        Boolean ShowRowStripes { get; set; }

        /// <summary>
        /// Gets or sets whether the table shows the totals row.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The table keeps the labels and the formulas of the hidden totals row, and writes them again when the row appears again.
        /// This applies to the labels and formulas from <see cref="IXLTableField"/>, not to a formula that you set in a cell.
        /// A save with a hidden totals row does not write its labels and formulas to the file.
        /// </para>
        /// <para>
        /// A custom formula changes like the formula of a cell. Thus a cell reference to the hidden totals row becomes
        /// <c>#REF!</c>. A structured reference, for example <c>Sales[[#Totals],[Amount]]</c>, stays.
        /// </para>
        /// <para>
        /// If you delete the full totals row, for example with its sheet row, the value becomes <c>false</c>. An insert that moves
        /// the full row out of the sheet has the same result. The table then does not keep the labels and the formulas.
        /// </para>
        /// <para>
        /// A loaded table can have no data row. The table then gets a data row before it shows the totals row.
        /// </para>
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        Boolean ShowTotalsRow { get; set; }

        XLTableTheme Theme { get; set; }

        /// <summary>
        /// Clears the contents of this table.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        new IXLTable Clear(XLClearOptions clearOptions = XLClearOptions.All);

        /// <summary>
        /// Get field of the table. If a header cell has a formula that needs a calculation, the method first calculates the
        /// changed formulas of the workbook. Then it finds the column that has the name now.
        /// </summary>
        /// <param name="fieldName">Name of the field. Field names are case-insensitive.</param>
        /// <returns>Requested field.</returns>
        /// <exception cref="ArgumentOutOfRangeException">Table doesn't contain <paramref name="fieldName"/> field.</exception>
        IXLTableField Field(string fieldName);

        IXLTableField Field(int fieldIndex);

        /// <summary>
        /// Gets the header row of the table.
        /// </summary>
        /// <returns>The header row, or <c>null</c> if the table does not show the header row.</returns>
        IXLRangeRow? HeadersRow();

        /// <summary>
        /// Appends the IEnumerable data elements and returns the range of the new rows.
        /// </summary>
        /// <param name="data">The IEnumerable data.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The range of the new rows, or <c>null</c> if <paramref name="data"/> is <c>null</c>, empty or a string.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets a blank data row, and the new rows are below it.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange? AppendData(IEnumerable? data, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Appends the IEnumerable data elements and returns the range of the new rows.
        /// </summary>
        /// <param name="data">The IEnumerable data.</param>
        /// <param name="transpose">if set to <c>true</c> the data will be transposed before inserting. The number of
        /// data rows is then the number of items of the longest record.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The range of the new rows, or <c>null</c> if <paramref name="data"/> is <c>null</c>, empty or a string.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets a blank data row, and the new rows are below it.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange? AppendData(IEnumerable? data, Boolean transpose, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Appends the data of a data table and returns the range of the new rows.
        /// </summary>
        /// <param name="dataTable">The data table.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The range of the new rows, or <c>null</c> if the data table has no rows.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets a blank data row, and the new rows are below it.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange? AppendData(DataTable dataTable, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Appends the IEnumerable data elements and returns the range of the new rows.
        /// </summary>
        /// <typeparam name="T"></typeparam>
        /// <param name="data">The table data.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The range of the new rows, or <c>null</c> if <paramref name="data"/> is <c>null</c>, empty or a string.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets a blank data row, and the new rows are below it.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange? AppendData<T>(IEnumerable<T>? data, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Replaces the IEnumerable data elements and returns the table's data range.
        /// </summary>
        /// <param name="data">The IEnumerable data.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The table's data range.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets one for the new data.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange ReplaceData(IEnumerable data, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Replaces the IEnumerable data elements and returns the table's data range.
        /// </summary>
        /// <param name="data">The IEnumerable data.</param>
        /// <param name="transpose">if set to <c>true</c> the data will be transposed before inserting. The number of
        /// data rows is then the number of items of the longest record.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The table's data range.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets one for the new data.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange ReplaceData(IEnumerable data, Boolean transpose, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Replaces the data from the records of a data table and returns the table's data range.
        /// </summary>
        /// <param name="dataTable">The data table.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The table's data range.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets one for the new data.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange ReplaceData(DataTable dataTable, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Replaces the IEnumerable data elements as a table and the table's data range.
        /// </summary>
        /// <typeparam name="T"></typeparam>
        /// <param name="data">The table data.</param>
        /// <param name="propagateExtraColumns">Applies to the columns without new data. If <c>true</c>, their new rows get the
        /// values and the formulas of the last data row. If <c>false</c>, a new row gets only the calculated column formula, as
        /// in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
        /// column without such a formula has blank cells in the new rows.</param>
        /// <returns>
        /// The table's data range.
        /// </returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// A loaded table can have no data row. The table then gets one for the new data.
        /// The method reads each record one time, before it changes the table. If a record throws, the table does not change.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// The sheet has too few columns for the data. Or two fields of this table or of a different table get the same name. The
        /// table does not change.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The new rows do not fit in the sheet, or they move a value out of it. Or they would put this table or a different table
        /// on cells of a table or of the autofilter of the sheet. Or they would move only some cells of a different table.
        /// </exception>
        IXLRange ReplaceData<T>(IEnumerable<T> data, Boolean propagateExtraColumns = false);

        /// <summary>
        /// Resizes the table to the specified range address.
        /// </summary>
        /// <remarks>
        /// For a table with a totals row, the resize moves the totals row to the last row of the new
        /// range. For this, the resize inserts cells and can delete cells. The resize does not insert
        /// or delete full rows of the sheet. The cells below move down or up. Each range object
        /// changes with its cells after an insert or a delete. This also applies to
        /// <paramref name="range"/>. After the resize, <paramref name="range"/> can have one row more
        /// or one row fewer. The table gets the address that <paramref name="range"/> had before the
        /// resize.
        /// The labels and the formulas of the old totals row move to the new one. A reference to a cell of
        /// the old totals row does not follow them. If the resize removes a column, it also removes the
        /// formula of its <see cref="IXLTableField.TotalsRowFunction"/>.
        /// In a different header row, a field stays in the table if a cell of the row has its name. Its total moves to the
        /// column of this cell.
        /// </remarks>
        /// <param name="range">The new table range.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(IXLRange range);

        /// <summary>
        /// Resizes the table to the specified range address.
        /// </summary>
        /// <param name="rangeAddress">The range boundaries.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(IXLRangeAddress rangeAddress);

        /// <summary>
        /// Resizes the table to the specified range address.
        /// </summary>
        /// <param name="rangeAddress">The range boundaries.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(string rangeAddress);

        /// <summary>
        /// Resizes the table to the specified range.
        /// </summary>
        /// <param name="firstCell">The first cell in the range.</param>
        /// <param name="lastCell">The last cell in the range.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(IXLCell firstCell, IXLCell lastCell);

        /// <summary>
        /// Resizes the table to the specified range.
        /// </summary>
        /// <param name="firstCellAddress">The first cell address in the worksheet.</param>
        /// <param name="lastCellAddress">The last cell address in the worksheet.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(string firstCellAddress, string lastCellAddress);

        /// <summary>
        /// Resizes the table to the specified range.
        /// </summary>
        /// <param name="firstCellAddress">The first cell address in the worksheet.</param>
        /// <param name="lastCellAddress">The last cell address in the worksheet.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(IXLAddress firstCellAddress, IXLAddress lastCellAddress);

        /// <summary>
        /// Resizes the table to the specified range.
        /// </summary>
        /// <param name="firstCellRow">The first cell's row of the range to return.</param>
        /// <param name="firstCellColumn">The first cell's column of the range to return.</param>
        /// <param name="lastCellRow">The last cell's row of the range to return.</param>
        /// <param name="lastCellColumn">The last cell's column of the range to return.</param>
        /// <exception cref="InvalidOperationException">
        /// The new range has no place for the header row, one data row and the totals row that the table shows. Or it overlaps a
        /// different table or the autofilter of the sheet. Or the move of the totals row moves only some of their cells, or it
        /// moves the header cells of the new range. The table does not change.
        /// </exception>
        /// <exception cref="ArgumentException">Two header cells of the new range have the same text. The table does not change.</exception>
        IXLTable Resize(int firstCellRow, int firstCellColumn, int lastCellRow, int lastCellColumn);

        new IXLAutoFilter SetAutoFilter();

        IXLTable SetEmphasizeFirstColumn();

        IXLTable SetEmphasizeFirstColumn(Boolean value);

        IXLTable SetEmphasizeLastColumn();

        IXLTable SetEmphasizeLastColumn(Boolean value);

        IXLTable SetShowAutoFilter();

        IXLTable SetShowAutoFilter(Boolean value);

        IXLTable SetShowColumnStripes();

        IXLTable SetShowColumnStripes(Boolean value);

        IXLTable SetShowHeaderRow();

        IXLTable SetShowHeaderRow(Boolean value);

        IXLTable SetShowRowStripes();

        IXLTable SetShowRowStripes(Boolean value);

        IXLTable SetShowTotalsRow();

        IXLTable SetShowTotalsRow(Boolean value);

        /// <summary>
        /// Gets the totals row of the table.
        /// </summary>
        /// <returns>The totals row, or <c>null</c> if the table does not show the totals row.</returns>
        IXLRangeRow? TotalsRow();

        /// <summary>
        /// Converts the table to an enumerable of dynamic objects
        /// </summary>
        IEnumerable<dynamic> AsDynamicEnumerable();

        /// <summary>
        /// Converts the table to a standard .NET System.Data.DataTable
        /// </summary>
        DataTable AsNativeDataTable();

        /// <summary>
        /// Copy the table and its cells to the same address of a different sheet.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The name of a table is unique in a workbook. If the workbook of the target already uses the name, the copy gets
        /// a number after the name. The formulas of the copied cells, conditional formats and data validations then use the
        /// new name of the table.
        /// </para>
        /// <para>
        /// If the filter has conditions, the method copies them and hides the same rows. If a row to hide has a
        /// cell with content beside the table, the copy has no conditions and the method hides no row.
        /// </para>
        /// </remarks>
        /// <param name="targetSheet">The sheet of the copy. It can be in a different workbook.</param>
        /// <returns>The new table.</returns>
        /// <exception cref="InvalidOperationException">
        /// The target is the sheet of this table. Or the cells of the copy have a table, an autofilter or an array formula.
        /// </exception>
        IXLTable CopyTo(IXLWorksheet targetSheet);
    }
}
