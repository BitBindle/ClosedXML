using System;

namespace ClosedXML.Excel
{
    public interface IXLTableRow : IXLRangeRow
    {
        IXLCell Field(Int32 index);

        /// <summary>
        /// Get the cell of a field in this row.
        /// </summary>
        /// <param name="name">The name of the field. The search is the same as in <see cref="IXLTable.Field(string)"/>.</param>
        /// <exception cref="ArgumentOutOfRangeException">The table does not have a field with the name.</exception>
        IXLCell Field(String name);

        new IXLTableRow Sort();

        new IXLTableRow SortLeftToRight(XLSortOrder sortOrder = XLSortOrder.Ascending, Boolean matchCase = false, Boolean ignoreBlanks = true);

        new IXLTableRow RowAbove();

        new IXLTableRow RowAbove(Int32 step);

        new IXLTableRow RowBelow();

        new IXLTableRow RowBelow(Int32 step);

        /// <summary>
        /// Clears the contents of this row.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        new IXLTableRow Clear(XLClearOptions clearOptions = XLClearOptions.All);

        new IXLTableRows InsertRowsAbove(int numberOfRows);

        new IXLTableRows InsertRowsBelow(int numberOfRows);
    }
}
