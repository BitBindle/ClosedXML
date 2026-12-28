// Keep this file CodeMaid organised and cleaned
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    public interface IXLTableRows : IEnumerable<IXLTableRow>
    {
        IXLStyle Style { get; set; }

        /// <summary>
        /// Adds a table row to this group.
        /// </summary>
        /// <param name="tableRow">The row table to add.</param>
        void Add(IXLTableRow tableRow);

        /// <summary>
        /// Returns the collection of cells.
        /// </summary>
        IXLCells Cells();

        /// <summary>
        /// Returns the collection of cells that have a value.
        /// </summary>
        IXLCells CellsUsed();

        /// <summary>
        /// Returns the collection of cells that have a value.
        /// </summary>
        /// <param name="options">The options to determine whether a cell is used.</param>
        IXLCells CellsUsed(XLCellsUsedOptions options);

        /// <summary>
        /// Clears the contents of these rows.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="System.InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        IXLTableRows Clear(XLClearOptions clearOptions = XLClearOptions.All);

        /// <summary>
        /// Deletes these rows of the table and shifts the rows below them accordingly. If a row is in the collection two times, the
        /// method deletes it one time.
        /// </summary>
        /// <exception cref="System.InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would delete the header row of
        /// a table, but not the full table. Or it would put a table on cells of a different table or of the autofilter of the
        /// sheet. The method does not change the sheet.
        /// </exception>
        void Delete();

        void Select();
    }
}
