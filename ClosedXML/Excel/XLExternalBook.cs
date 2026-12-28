using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Extensions;
using ClosedXML.Graphics;

namespace ClosedXML.Excel;

/// <summary>
/// The values of a different workbook that the file keeps for its formulas. A formula has the number of the book, for example
/// <c>[1]Sheet1!A1</c>. ClosedXML does not open the file of the different workbook.
/// </summary>
/// <param name="graphicEngine">The graphic engine of the workbook with the formulas, so that the values do not need a new one.</param>
/// <param name="file">The relationship to the file of the different workbook.</param>
internal sealed class XLExternalBook(IXLGraphicEngine? graphicEngine, XLExternalFile? file) : IDisposable
{
    private readonly XLWorkbook _workbook = new(new LoadOptions { GraphicEngine = graphicEngine }) { IsExternalBook = true };
    private readonly List<ExternalSheet> _sheets = [];
    private readonly List<(string Name, uint? SheetIndex, string? RefersTo)> _names = [];

    /// <summary>
    /// The file of the different workbook, or <c>null</c> if the link has no file.
    /// </summary>
    internal XLExternalFile? File { get; } = file;

    internal IReadOnlyList<ExternalSheet> Sheets => _sheets;

    internal IReadOnlyList<(string Name, uint? SheetIndex, string? RefersTo)> Names => _names;

    /// <summary>
    /// Could the reader read the part of the book? If not, the book has no values and no names.
    /// </summary>
    internal bool IsReadable { get; init; } = true;

    /// <summary>
    /// The number of the changes by <see cref="AddContent"/>. A book that comes from the file of the workbook has the number 0.
    /// </summary>
    internal int Version { get; private set; }

    public void Dispose() => _workbook.Dispose();

    /// <summary>
    /// Add the sheets, the names and the values that only the other book has. Both books are for the same file.
    /// </summary>
    /// <remarks>A file has only the values that its formulas need. So a copied formula can need more values than the target has.</remarks>
    /// <returns><c>true</c>, if the method changed this book.</returns>
    internal bool AddContent(XLExternalBook other)
    {
        var isChanged = false;
        var sheetIndexes = new uint[other._sheets.Count];
        for (var i = 0; i < sheetIndexes.Length; i++)
        {
            var otherSheet = other._sheets[i];
            var index = _sheets.FindIndex(x => XLHelper.SheetComparer.Equals(x.Worksheet.Name, otherSheet.Worksheet.Name));
            if (index < 0)
            {
                index = _sheets.Count;
                AddSheet(otherSheet.Worksheet.Name);
                isChanged = true;
            }

            sheetIndexes[i] = (uint)index;
            isChanged |= _sheets[index].AddCells(otherSheet);
        }

        foreach (var (name, otherSheetIndex, refersTo) in other._names)
        {
            // The number of the sheet comes from the file, so it can be wrong.
            if (otherSheetIndex >= sheetIndexes.Length)
                continue;

            var sheetIndex = otherSheetIndex is null ? (uint?)null : sheetIndexes[(int)otherSheetIndex.Value];
            var index = _names.FindIndex(x => x.SheetIndex == sheetIndex && XLHelper.NameComparer.Equals(x.Name, name));
            if (index < 0)
                _names.Add((name, sheetIndex, refersTo));
            else if (_names[index].RefersTo is null && refersTo is not null)
                _names[index] = (name, sheetIndex, refersTo);
            else
                continue;

            isChanged = true;
        }

        if (isChanged)
            Version++;

        return isChanged;
    }

    /// <exception cref="ArgumentException">The name is not valid, or a different sheet has the name.</exception>
    internal void AddSheet(string name)
    {
        _sheets.Add(new ExternalSheet((XLWorksheet)_workbook.AddWorksheet(name)));
    }

    /// <summary>
    /// Get a sheet from its index in the file.
    /// </summary>
    internal ExternalSheet? GetSheet(uint index) => index < _sheets.Count ? _sheets[(int)index] : null;

    internal void AddName(string name, uint? sheetIndex, string? refersTo) => _names.Add((name, sheetIndex, refersTo));

    /// <summary>
    /// Get the reference to cells of the book.
    /// </summary>
    /// <param name="node">The reference.</param>
    /// <param name="anchor">The cell of a relative reference in the formula of a defined name.</param>
    internal AnyValue GetReference(ReferenceNode node, Point anchor)
    {
        var prefix = node.Prefix!;
        var sheets = prefix.FirstSheet is null
            ? _sheets.Where(x => XLHelper.SheetComparer.Equals(x.Worksheet.Name, prefix.Sheet)).ToList()
            : prefix.GetWorksheets(_workbook)?.Select(x => _sheets[x.Position - 1]).ToList();
        if (sheets is null || sheets.Count == 0)
        {
            // The formula of a defined name has the address for the cell A1.
            var address = node.IsA1 ? node.Address : node.ReferenceArea.ToA1(new Point(1, 1)).GetDisplayStringA1();
            throw new NotImplementedException($"The file does not have the sheet of the different workbook for the reference {address}.");
        }

        var areas = new List<XLRangeAddress>(sheets.Count);
        foreach (var sheet in sheets)
        {
            var area = node.GetNormalAddress(sheet.Worksheet, anchor);
            switch (sheet.State)
            {
                case ExternalSheetState.NoValues or ExternalSheetState.Unreadable:
                    throw new NotImplementedException($"The file does not have readable values of the sheet '{sheet.Worksheet.Name}' of a different workbook.");
                case ExternalSheetState.NotRefreshed when !sheet.HasAllCells(Area.FromRangeAddress(area)):
                    return XLError.CellReference;
            }

            areas.Add(area);
        }

        return new Reference(areas) { IsThreeDimensional = areas.Count > 1 };
    }

    /// <summary>
    /// Get the value of a defined name of the book. The file has only the reference of the name.
    /// </summary>
    /// <param name="sheetName">The sheet of the name in the formula, or <c>null</c>.</param>
    /// <param name="name">The name.</param>
    /// <param name="engine">The engine that reads the reference.</param>
    /// <param name="anchor">The cell that uses the name.</param>
    /// <exception cref="NotImplementedException">The name does not refer to one range, or the file does not have the name or the sheet.</exception>
    internal AnyValue GetName(string? sheetName, string name, XLCalcEngine engine, Point anchor)
    {
        var sheetIndex = _sheets.FindIndex(x => XLHelper.SheetComparer.Equals(x.Worksheet.Name, sheetName));
        if (sheetName is not null && sheetIndex == -1)
            throw new NotImplementedException($"The file does not have the sheet '{sheetName}' of the different workbook for the name '{name}'.");

        var found = _names
            .Where(x => XLHelper.NameComparer.Equals(x.Name, name) && (x.SheetIndex is null || x.SheetIndex == sheetIndex))
            .OrderBy(x => x.SheetIndex is null)
            .Select(x => x.RefersTo)
            .FirstOrDefault();
        return (found is null ? null : Parse(found)) switch
        {
            ReferenceNode { Prefix: { File: null } } reference => GetReference(reference, anchor),
            ScalarNode { Value.IsError: true } error => error.Value.ToAnyValue(),
            _ => throw new NotImplementedException($"The file does not have a reference to one range for the name '{name}' of a different workbook.")
        };

        AstNode? Parse(string text)
        {
            try
            {
                return engine.ParseNameFormula(text, isValid: false);
            }
            catch (ExpressionParseException)
            {
                return null;
            }
        }
    }

    internal enum ExternalSheetState
    {
        /// <summary>
        /// The file has no cells for the sheet.
        /// </summary>
        NoValues,

        /// <summary>
        /// The file has a value for the sheet that is not readable. A formula with a missing value has a wrong result, so no formula
        /// can use the sheet.
        /// </summary>
        Unreadable,

        /// <summary>
        /// The file has the values of the cells that the formulas need. All other cells are blank.
        /// </summary>
        HasValues,

        /// <summary>
        /// Excel could not read the sheet. Only the cells of the file have a value. All other cells are <c>#REF!</c>.
        /// </summary>
        NotRefreshed,
    }

    internal sealed class ExternalSheet(XLWorksheet worksheet)
    {
        private readonly HashSet<Point> _cells = [];

        internal XLWorksheet Worksheet { get; } = worksheet;

        internal ExternalSheetState State { get; set; }

        /// <summary>
        /// Get the cells that the file has, from left to right and from top to bottom.
        /// </summary>
        internal IEnumerable<(Point Point, XLCellValue Value)> GetCells()
        {
            var values = Worksheet.Internals.CellsCollection.ValueSlice;
            if (State == ExternalSheetState.NotRefreshed)
            {
                foreach (var point in _cells.OrderBy(static x => x.Row).ThenBy(static x => x.Column))
                    yield return (point, values.GetCellValue(point));

                yield break;
            }

            using var points = values.GetEnumerator(Area.Full);
            while (points.MoveNext())
                yield return (points.Current, values.GetCellValue(points.Current));
        }

        /// <summary>
        /// Add the cells of a different copy of the sheet. If both copies have a value for a cell, the sheet keeps its value. But if
        /// Excel could read only the other sheet, the sheet gets the value of the other one.
        /// </summary>
        /// <remarks>
        /// An unreadable sheet stays the same. If it had the cells of the other sheet, its unreadable cells would be blank.
        /// </remarks>
        /// <returns><c>true</c>, if the method changed the sheet.</returns>
        internal bool AddCells(ExternalSheet other)
        {
            if (State == ExternalSheetState.Unreadable || other.State is ExternalSheetState.NoValues or ExternalSheetState.Unreadable)
                return false;

            // The values of a sheet that Excel could not read can be old. So they do not replace a value.
            var values = Worksheet.Internals.CellsCollection.ValueSlice;
            var replacesValues = State != other.State && State != ExternalSheetState.HasValues;
            var isChanged = replacesValues;
            if (replacesValues)
            {
                _cells.Clear();
                State = other.State;
            }

            foreach (var (point, value) in other.GetCells())
            {
                var hasCell = State == ExternalSheetState.NotRefreshed ? _cells.Contains(point) : value.IsBlank;
                if (!replacesValues && (hasCell || !values.GetCellValue(point).IsBlank))
                    continue;

                SetCell(point, value);
                isChanged = true;
            }

            return isChanged;
        }

        internal void SetCell(Point point, XLCellValue value)
        {
            Worksheet.Internals.CellsCollection.ValueSlice.SetCellValue(point, value);
            if (State == ExternalSheetState.NotRefreshed)
                _cells.Add(point);
        }

        internal bool HasAllCells(Area area)
        {
            return (long)area.Width * area.Height <= _cells.Count && area.All(_cells.Contains);
        }
    }
}
