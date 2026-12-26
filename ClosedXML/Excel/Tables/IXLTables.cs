// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;

namespace ClosedXML.Excel
{
    public interface IXLTables : IEnumerable<IXLTable>
    {
        /// <summary>
        /// Add a table to the tables of the sheet, for example a table from <see cref="IXLRange.AsTable()"/> or a removed table.
        /// </summary>
        /// <param name="table">The table.</param>
        /// <exception cref="ArgumentException">A table of the workbook has the same name. The method then does not change the workbook.</exception>
        /// <exception cref="InvalidOperationException">
        /// The table overlaps a different table of the sheet or the autofilter of the sheet. Or the table has no cells, because
        /// an insert or a delete removed them after the remove of the table.
        /// </exception>
        void Add(IXLTable table);

        /// <summary>
        /// Clears the contents of these tables.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        IXLTables Clear(XLClearOptions clearOptions = XLClearOptions.All);

        Boolean Contains(String name);

        void Remove(Int32 index);

        void Remove(String name);

        IXLTable Table(Int32 index);

        IXLTable Table(String name);

        Boolean TryGetTable(String tableName, [NotNullWhen(true)] out IXLTable? table);
    }
}
