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
        private readonly Dictionary<String, XLTable> _tables;

        public XLTables()
        {
            _tables = new Dictionary<String, XLTable>(StringComparer.OrdinalIgnoreCase);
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
            _tables.Add(table.Name, xlTable);
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.RememberTable(xlTable);

            // A removed table can come back. If a save deleted its part, the table gets a new part.
            if (xlTable.RelId is { } relId && !Deleted.Remove(relId))
                xlTable.RelId = null;

            // The table blocks each spill in its area. Remove the values first, so they don't become field names.
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.Internals.CellsCollection.FormulaSlice.Spills.RetractAll(xlTable.Area);

            xlTable.OnAddedToTables();
            if (xlTable.RangeAddress.IsValid)
                xlTable.Worksheet.InvalidateSpills(xlTable.Area);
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

            // An insert can move the table out of the sheet. Then the table blocks no spill.
            if (table.RangeAddress.IsValid)
                table.Worksheet.InvalidateSpills(table.Area);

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

        #endregion IXLTables Members

        #region ISheetListener

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
        {
            ModifyHiddenTotalsRowFormulas(new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, insertedArea), true));
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
        {
            ModifyHiddenTotalsRowFormulas(new ReferenceShiftOnInsertRefModVisitor(new SheetArea(sheet.Name, insertedArea), false));
        }

        void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
        {
            ModifyHiddenTotalsRowFormulas(new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, deletedArea), XLShiftDeletedCells.ShiftCellsLeft));
        }

        void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
        {
            ModifyHiddenTotalsRowFormulas(new ReferenceShiftOnDeleteRefModVisitor(new SheetArea(sheet.Name, deletedArea), XLShiftDeletedCells.ShiftCellsUp));
        }

        #endregion ISheetListener

        void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
        {
            ModifyHiddenTotalsRowFormulas(new RenameRefModVisitor
            {
                Sheets = new Dictionary<string, string?> { { oldSheetName, newSheetName } }
            });
        }

        private void ModifyHiddenTotalsRowFormulas(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            foreach (var table in _tables.Values)
                table.ModifyHiddenTotalsRowFormulas(visitor);
        }
    }
}
