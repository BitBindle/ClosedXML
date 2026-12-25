using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    /// <summary>
    /// Holds the field names of tables during an operation, for example a save or a copy. The operation can calculate the
    /// workbook, and then a header formula can have a new result. Until the dispose, the tables do not read their header rows,
    /// so all steps of the operation use the same names.
    /// </summary>
    internal sealed class FieldNameHold : IDisposable
    {
        private readonly List<XLTable> _tables;

        /// <param name="tables">
        /// The tables. Calculate their header cells before. A table with two equal header texts has no names to hold.
        /// </param>
        internal FieldNameHold(IEnumerable<XLTable> tables)
        {
            _tables = tables.Where(table => table.TryHoldFieldNames()).ToList();
        }

        private FieldNameHold(List<XLTable> tables)
        {
            _tables = tables;
        }

        /// <summary>
        /// Hold the names of the tables while an operation changes their header cells one after the other. The formulas of the
        /// workbook use the names from before the operation.
        /// </summary>
        internal static FieldNameHold ForChange(IEnumerable<XLTable> tables)
        {
            var changedTables = tables.ToList();
            changedTables.ForEach(table => table.HoldLastFieldNames());
            return new FieldNameHold(changedTables);
        }

        public void Dispose() => _tables.ForEach(table => table.ReleaseFieldNames());
    }
}
