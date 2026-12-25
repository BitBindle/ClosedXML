using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    using System.Collections;

    internal class XLTables : IXLTables, IEnumerable<XLTable>, ISheetListener, IWorkbookListener
    {
        /// <summary>
        /// The comparer of table names.
        /// </summary>
        internal static readonly StringComparer NameComparer = StringComparer.OrdinalIgnoreCase;

        private readonly Dictionary<String, XLTable> _tables;

        public XLTables()
        {
            _tables = new Dictionary<String, XLTable>(NameComparer);
            Deleted = new HashSet<String>();
        }

        internal ICollection<String> Deleted { get; }

        #region IXLTables Members

        bool IXLTables.TryGetTable(string tableName, [NotNullWhen(true)] out IXLTable? table)
        {
            if (TryGetTable(tableName, out var foundTable))
            {
                table = foundTable;
                return true;
            }

            table = default;
            return false;
        }

        public void Add(IXLTable table) => Add((XLTable)table, readCells: true);

        /// <param name="xlTable">The table.</param>
        /// <param name="readCells">
        /// Calculate the header row and read the fields from the cells? If not, the caller sets the fields. A calculation before
        /// the fields have their totals gives wrong results.
        /// </param>
        internal void Add(XLTable xlTable, bool readCells)
        {
            _tables.Add(xlTable.Name, xlTable);
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.RememberTable(xlTable);

            // A removed table can come back. If a save deleted its part, the table gets a new part.
            if (xlTable.RelId is { } relId && !Deleted.Remove(relId))
                xlTable.RelId = null;

            // The table blocks each spill in its area. Remove the values first, so they don't become field names.
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.Internals.CellsCollection.FormulaSlice.Spills.RetractAll(xlTable.Area);

            if (readCells)
                xlTable.OnAddedToTables();

            xlTable.OnFilteredRowsChanged();
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.InvalidateSpills(xlTable.Area);

            OnChanged(xlTable, xlTable.Name);
        }

        public IXLTables Clear(XLClearOptions clearOptions = XLClearOptions.All)
        {
            using (ArrayFormulaShiftCheck.BeginClear(_tables.Values, clearOptions))
                _tables.Values.ForEach(t => t.Clear(clearOptions));
            return this;
        }

        public Boolean Contains(String name)
        {
            return _tables.ContainsKey(name);
        }

        public Dictionary<string, XLTable>.ValueCollection.Enumerator GetEnumerator()
        {
            return _tables.Values.GetEnumerator();
        }

        IEnumerator<XLTable> IEnumerable<XLTable>.GetEnumerator() => GetEnumerator();

        IEnumerator<IXLTable> IEnumerable<IXLTable>.GetEnumerator() => GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        public void Remove(Int32 index)
        {
            this.Remove(_tables.ElementAt(index).Key);
        }

        public void Remove(String name)
        {
            if (!_tables.TryGetValue(name, out var table))
                throw new ArgumentOutOfRangeException(nameof(name), $"Unable to delete table because the table name {name} could not be found.");

            _tables.Remove(name);
            table.Worksheet.ForgetTable(table);
            table.OnFilteredRowsChanged();

            // An insert can move the table out of the sheet. Then the table blocks no spill.
            if (table.RangeAddress.IsValid)
                table.Worksheet.InvalidateSpills(table.Area);

            OnChanged(table, name);

            var relId = table.RelId;

            if (relId is not null)
                Deleted.Add(relId);
        }

        /// <summary>
        /// Changes the key of a table in the list after a change of its name.
        /// </summary>
        internal void Rename(String oldName, XLTable table)
        {
            _tables.Remove(oldName);
            _tables.Add(table.Name, table);
            OnChanged(table, oldName);
            OnChanged(table, table.Name);
        }

        /// <summary>
        /// Call after a change of a table of the sheet. The formulas with a reference to the table become dirty.
        /// </summary>
        internal static void OnChanged(XLTable table, String name)
        {
            // An invalid address keeps its sheet.
            var sheet = table.Worksheet;
            sheet.Workbook.CalcEngine.OnTableChanged(sheet, name);
        }

        public IXLTable Table(Int32 index)
        {
            return _tables.ElementAt(index).Value;
        }

        public IXLTable Table(String name)
        {
            if (TryGetTable(name, out var table))
                return table;

            throw new ArgumentOutOfRangeException(nameof(name), $"Table {name} was not found.");
        }

        internal bool TryGetTable(string tableName, [NotNullWhen(true)] out XLTable? table)
        {
            return _tables.TryGetValue(tableName, out table);
        }

        /// <summary>
        /// Try to find the table that contains the cell.
        /// </summary>
        internal bool TryGetTable(Point point, [NotNullWhen(true)] out XLTable? table)
        {
            foreach (var sheetTable in _tables.Values)
            {
                if (sheetTable.RangeAddress.IsValid && sheetTable.Area.Contains(point))
                {
                    table = sheetTable;
                    return true;
                }
            }

            table = null;
            return false;
        }

        #endregion IXLTables Members

        #region ISheetListener

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
        {
            Shift(new XLCellShift(sheet, insertedArea, true, true));
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
        {
            Shift(new XLCellShift(sheet, insertedArea, true, false));
        }

        void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
        {
            Shift(new XLCellShift(sheet, deletedArea, false, false));
        }

        void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
        {
            Shift(new XLCellShift(sheet, deletedArea, false, true));
        }

        private void Shift(XLCellShift shift)
        {
            foreach (var table in _tables.Values)
                table.ShiftFields(shift);

            foreach (var formula in _tables.Values.SelectMany(table => table.HiddenTotalsRowFormulas))
                formula.Shift(shift);

            foreach (var formula in _tables.Values.SelectMany(table => table.CalculatedColumnFormulas))
                formula.Shift(shift);
        }

        #endregion ISheetListener

        void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
        {
            ChangeNames(RenameRefModVisitor.ForSheet(oldSheetName, newSheetName));
        }

        void IWorkbookListener.OnSheetDeleted(string sheetName)
        {
            ChangeNames(new DeletedSheetVisitor(sheetName));
        }

        private void ChangeNames(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            foreach (var formula in _tables.Values.SelectMany(table => table.HiddenTotalsRowFormulas))
                formula.ChangeNames(visitor);

            foreach (var formula in _tables.Values.SelectMany(table => table.CalculatedColumnFormulas))
                formula.ChangeNames(visitor);
        }
    }
}
