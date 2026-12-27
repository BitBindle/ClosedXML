using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using System.Runtime.CompilerServices;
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

        /// <summary>
        /// The table objects that are not in the list of the sheet. The garbage collector removes an object that nobody holds.
        /// </summary>
        private readonly ConditionalWeakTable<XLTable, Object?> _unlistedTables = [];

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

        public void Add(IXLTable table)
        {
            var xlTable = (XLTable)table;

            // After the remove of the table, a shift can delete its cells or move them out of the sheet. The save needs the cells.
            if (!xlTable.RangeAddress.IsValid)
                throw new InvalidOperationException($"The table '{xlTable.Name}' has no cells in the sheet.");

            // A newer table can have the name. The check also finds the table itself, because a sheet has a table one time.
            XLTable.ThrowIfNameIsUsed(xlTable.Worksheet.Workbook.WorksheetsInternal, xlTable.Name, nameof(table));

            // A table that the user removed can have cells of a newer table or of a newer filter now.
            xlTable.Worksheet.CheckRangeNotOverlappingOtherEntities(xlTable, resizedTable: xlTable);
            Add(xlTable, readCells: true);
        }

        /// <param name="xlTable">The table.</param>
        /// <param name="readCells">
        /// Calculate the header row and read the fields from the cells? If not, the caller sets the fields. A calculation before
        /// the fields have their totals gives wrong results.
        /// </param>
        internal void Add(XLTable xlTable, bool readCells)
        {
            _tables.Add(xlTable.Name, xlTable);
            xlTable.IsRemoved = false;
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.RememberTable(xlTable);

            // A removed table can come back. If a save deleted its part, the table gets a new part.
            if (xlTable.RelId is { } relId && !Deleted.Remove(relId))
                xlTable.RelId = null;

            // The table blocks each spill in its area. Remove the values first, so they don't become field names.
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.Internals.CellsCollection.FormulaSlice.Spills.RetractAll(xlTable.Area);

            xlTable.OnAddedToTables(readCells);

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
            AddUnlisted(table);
            table.IsRemoved = true;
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
        /// Call for a table that the sheet does not have, for example from <see cref="IXLRange.AsTable()"/>. The user can hold a
        /// removed table and add it again. The object changes with the cells and the names of the workbook, like the other tables.
        /// </summary>
        internal void AddUnlisted(XLTable table) => _unlistedTables.AddOrUpdate(table, null);

        /// <summary>
        /// Is the object a table of the sheet? A new table has no name yet.
        /// </summary>
        internal bool IsListed(XLTable table) => table.NameOrNull is { } name && TryGetTable(name, out var listedTable) && listedTable == table;

        /// <summary>
        /// Get the tables of the sheet and the other table objects that the user can still hold.
        /// </summary>
        internal List<XLTable> GetAllTables()
        {
            // An object can become a table of the sheet later.
            var tables = _tables.Values.ToList();
            tables.AddRange(_unlistedTables.Select(pair => pair.Key).Where(table => !IsListed(table)));
            return tables;
        }

        /// <summary>
        /// Changes the key of a table in the list after a change of its name.
        /// </summary>
        internal void Rename(String oldName, XLTable table)
        {
            _tables.Remove(oldName);
            _tables.Add(table.Name, table);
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
        /// Does the sheet have a table with the name? Unlike the method with a <see cref="string"/>, the search needs no new text.
        /// </summary>
        internal bool Contains(ReadOnlySpan<char> name)
        {
            return _tables.GetAlternateLookup<ReadOnlySpan<char>>().ContainsKey(name);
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
            var tables = GetAllTables();
            foreach (var table in tables)
                table.ShiftFields(shift);

            foreach (var formula in tables.SelectMany(table => table.HiddenTotalsRowFormulas))
                formula.Shift(shift);

            foreach (var formula in tables.SelectMany(table => table.CalculatedColumnFormulas))
                formula.Shift(shift);
        }

        #endregion ISheetListener

        void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
        {
            ChangeNames(RenameRefModVisitor.ForSheet(oldSheetName, newSheetName));
        }

        void IWorkbookListener.OnSheetDeleted(DeletedSheetVisitor visitor)
        {
            ChangeNames(visitor);
        }

        void IWorkbookListener.OnSheetMoved(MovedSheetVisitor visitor)
        {
            ChangeNames(visitor);
        }

        void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
        {
            var tables = GetAllTables();
            foreach (var formula in tables.SelectMany(table => table.TotalsRowFormulasWithoutCell))
                formula.RenameReferences(rename);

            foreach (var formula in tables.SelectMany(table => table.CalculatedColumnFormulas))
                formula.RenameReferences(rename);

            if (rename is XLTableRename tableRename)
            {
                foreach (var table in tables.Where(table => !IsListed(table)))
                    table.OnOtherTableRenamed(tableRename);
            }
        }

        private void ChangeNames(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            var tables = GetAllTables();
            foreach (var formula in tables.SelectMany(table => table.HiddenTotalsRowFormulas))
                formula.ChangeNames(visitor);

            foreach (var formula in tables.SelectMany(table => table.CalculatedColumnFormulas))
                formula.ChangeNames(visitor);
        }
    }
}
