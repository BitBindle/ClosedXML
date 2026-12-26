using System;
using System.Collections.Generic;
using ClosedXML.Excel.CalcEngine;

namespace ClosedXML.Excel
{
    internal class FormulaSlice : ISlice
    {
        private readonly XLWorksheet _sheet;
        private readonly XLCalcEngine _engine;
        private readonly Slice<XLCellFormula?> _formulas = new();

        public FormulaSlice(XLWorksheet sheet)
        {
            _sheet = sheet;
            _engine = sheet.Workbook.CalcEngine;
            Spills = new SpillTracker(sheet, _engine);
        }

        /// <summary>
        /// The spill ranges of the dynamic array formulas.
        /// </summary>
        internal SpillTracker Spills { get; }

        /// <inheritdoc cref="Slice{TElement}.ChangeCount"/>
        internal long ChangeCount => _formulas.ChangeCount;

        public bool IsEmpty => _formulas.IsEmpty;

        /// <summary>
        /// The data table formulas that were set in the sheet. The list can have formulas that the sheet
        /// does not have anymore. <see cref="GetDataTables"/> removes them.
        /// </summary>
        private readonly HashSet<XLCellFormula> _dataTables = new(ReferenceEqualityComparer.Instance);

        /// <summary>
        /// A cached delegate for <see cref="IsRemovedDataTable"/>, so that <see cref="GetDataTables"/> does not allocate.
        /// </summary>
        private System.Predicate<XLCellFormula>? _isRemovedDataTable;

        public int MaxColumn => _formulas.MaxColumn;

        public int MaxRow => _formulas.MaxRow;

        public Dictionary<int, int>.KeyCollection UsedColumns => _formulas.UsedColumns;

        public IEnumerable<int> UsedRows => _formulas.UsedRows;

        public void Clear(Area area)
        {
            Spills.RemoveFormulas(this, area);
            _formulas.Clear(area);
        }

        public void DeleteAreaAndShiftLeft(Area areaToDelete)
        {
            _formulas.DeleteAreaAndShiftLeft(areaToDelete);
            Spills.Refresh(this);
        }

        public void DeleteAreaAndShiftUp(Area areaToDelete)
        {
            _formulas.DeleteAreaAndShiftUp(areaToDelete);
            Spills.Refresh(this);
        }

        public IEnumerator<Point> GetEnumerator(Area area, bool reverse = false)
        {
            return _formulas.GetEnumerator(area, reverse);
        }

        public void InsertAreaAndShiftDown(Area areaToInsert)
        {
            _formulas.InsertAreaAndShiftDown(areaToInsert);
            Spills.Refresh(this);
        }

        public void InsertAreaAndShiftRight(Area areaToInsert)
        {
            _formulas.InsertAreaAndShiftRight(areaToInsert);
            Spills.Refresh(this);
        }

        public bool IsUsed(Point address)
        {
            return _formulas.IsUsed(address);
        }

        public void Swap(Point sp1, Point sp2)
        {
            var value1 = _formulas[sp1];
            var value2 = _formulas[sp2];

            value1 = value1?.GetMovedTo(sp1, sp2);
            value2 = value2?.GetMovedTo(sp2, sp1);

            Set(sp1, value2, skipUnparsable: true);
            Set(sp2, value1, skipUnparsable: true);
        }

        /// <summary>
        /// Throw before the first change of the cells if a swap can't move a formula.
        /// </summary>
        /// <param name="range">The range with the cells.</param>
        /// <param name="isMoved">Does the swap move the cell?</param>
        internal void ThrowIfNotMovable(Area range, Func<Point, Boolean> isMoved)
        {
            using var enumerator = GetForwardEnumerator(range);
            while (enumerator.MoveNext())
            {
                if (enumerator.Current is { } formula && isMoved(enumerator.Point))
                    formula.ThrowIfNotMovable();
            }
        }

        internal XLCellFormula? Get(Point point)
        {
            return _formulas[point];
        }

        /// <summary>
        /// Get the data table formulas of the sheet. A data table has its formula only in the first cell of
        /// its range.
        /// </summary>
        internal IReadOnlyCollection<XLCellFormula> GetDataTables()
        {
            if (_dataTables.Count == 0)
                return _dataTables;

            // An insert or a delete changes the range of a formula and moves the formula with its first cell.
            _dataTables.RemoveWhere(_isRemovedDataTable ??= IsRemovedDataTable);
            return _dataTables;
        }

        /// <summary>
        /// Get the data table that has the cell in its range. Each write to a cell calls the method, so it does not allocate.
        /// </summary>
        internal XLCellFormula? GetDataTable(Point point)
        {
            if (GetDataTables().Count == 0)
                return null;

            foreach (var dataTable in _dataTables)
            {
                if (dataTable.Range.Contains(point))
                    return dataTable;
            }

            return null;
        }

        /// <summary>
        /// Get the last row and the last column of the ranges of all data tables, or 0. A calculation can call the method for each
        /// cell of a range, so it does not allocate.
        /// </summary>
        internal (int Row, int Column) GetLastDataTableCell()
        {
            if (GetDataTables().Count == 0)
                return (0, 0);

            var (row, column) = (0, 0);
            foreach (var dataTable in _dataTables)
                (row, column) = (Math.Max(row, dataTable.Range.BottomRow), Math.Max(column, dataTable.Range.RightColumn));

            return (row, column);
        }

        /// <summary>
        /// Get the formula that calculates the value of a cell without a formula. It is a dynamic array formula or a data table.
        /// </summary>
        internal XLCellFormula? GetOwner(Point point) => Spills.GetOwner(point) ?? GetDataTable(point);

        private bool IsRemovedDataTable(XLCellFormula dataTable)
        {
            return !ReferenceEquals(_formulas[dataTable.Range.FirstPoint], dataTable);
        }

        /// <param name="point">The cell.</param>
        /// <param name="formula">The new formula, or <c>null</c> for no formula.</param>
        /// <param name="skipUnparsable">
        /// Accept a formula that the parser can't read? The move of a formula must not throw for the text that the cell
        /// already had.
        /// </param>
        internal void Set(Point point, XLCellFormula? formula, bool skipUnparsable = false)
        {
            // Can't ref, because it is an alias for a memory and thus wouldn't hold old formula.
            var original = _formulas[point];
            if (ReferenceEquals(original, formula))
                return;

            Spills.OnFormulaChanging(point, original, formula);
            _formulas.Set(point, formula);
            if (formula?.Type == FormulaType.DataTable)
                _dataTables.Add(formula);

            // Remove first, so calc chain doesn't choke on two formulas
            // in one cell when changing a formula of a cell.
            var bookPoint = new SheetPoint(_sheet.Name, point);
            if (original is not null)
                _engine.RemoveFormula(bookPoint, original);

            if (formula is not null)
                _engine.AddNormalFormula(bookPoint, _sheet.Name, formula, _sheet.Workbook, skipUnparsable);
        }

        /// <summary>
        /// Set all cells in a <paramref name="range"/> to the array formula.
        /// </summary>
        /// <remarks>
        /// This method doesn't check that formula doesn't damage other array formulas.
        /// </remarks>
        internal void SetArray(Area range, XLCellFormula? arrayFormula)
        {
            for (var row = range.TopRow; row <= range.BottomRow; ++row)
            {
                for (var col = range.LeftColumn; col <= range.RightColumn; ++col)
                {
                    var point = new Point(row, col);
                    var original = _formulas[point];

                    Spills.OnFormulaChanging(point, original, arrayFormula);
                    _formulas.Set(point, arrayFormula);

                    // The formula removal removes formula from dependency tree
                    // (number of cells formula affects doesn't matter) and also
                    // removes point from the calc chain. Therefore, it works for
                    // array and normal formulas.
                    var bookPoint = new SheetPoint(_sheet.Name, point);
                    if (original is not null)
                        _engine.RemoveFormula(bookPoint, original);
                }
            }

            if (arrayFormula is not null)
                _engine.AddArrayFormula(range, arrayFormula, _sheet);
        }

        /// <summary>
        /// Get an enumerator of the cells with a formula. A cell without a formula is not enumerated,
        /// but the type of the value is nullable, because the slice can store null.
        /// </summary>
        internal Slice<XLCellFormula?>.Enumerator GetForwardEnumerator(Area range)
        {
            return new Slice<XLCellFormula?>.Enumerator(_formulas, range);
        }

        /// <summary>
        /// Mark all formulas in a range as dirty.
        /// </summary>
        internal void MarkDirty(Area range)
        {
            _engine.OnContentChanged();
            using var enumerator = GetForwardEnumerator(range);
            while (enumerator.MoveNext())
            {
                if (enumerator.Current is { } formula)
                    formula.IsDirty = true;
            }
        }
    }
}
