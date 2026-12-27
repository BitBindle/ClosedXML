using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;

namespace ClosedXML.Excel
{
    internal class XLWorksheets : IXLWorksheets, IEnumerable<XLWorksheet>
    {
        private readonly XLWorkbook _workbook;
        private readonly Dictionary<string, XLWorksheet> _worksheets = new(XLHelper.SheetComparer);
        internal ICollection<String> Deleted { get; private set; }

        /// <summary>
        /// SheetId that will be assigned to next created sheet.
        /// </summary>
        private UInt32 _nextSheetId = 1;

        #region Constructor

        public XLWorksheets(XLWorkbook workbook)
        {
            _workbook = workbook;
            Deleted = new HashSet<String>();
        }

        #endregion Constructor

        #region IEnumerable<XLWorksheet> Members

        public IEnumerator<XLWorksheet> GetEnumerator()
        {
            return ((IEnumerable<XLWorksheet>)_worksheets.Values).GetEnumerator();
        }

        #endregion IEnumerable<XLWorksheet> Members

        #region IXLWorksheets Members

        public int Count
        {
            [DebuggerStepThrough]
            get { return _worksheets.Count; }
        }

        public Boolean Contains(String sheetName)
        {
            return _worksheets.ContainsKey(sheetName);
        }

        bool IXLWorksheets.TryGetWorksheet(string sheetName, [NotNullWhen(true)] out IXLWorksheet? worksheet)
        {
            if (TryGetWorksheet(sheetName, out var foundSheet))
            {
                worksheet = foundSheet;
                return true;
            }

            worksheet = null;
            return false;
        }

        internal bool TryGetWorksheet(string sheetName, [NotNullWhen(true)] out XLWorksheet? worksheet)
        {
            return _worksheets.TryGetValue(sheetName, out worksheet);
        }

        public IXLWorksheet Worksheet(string sheetName)
        {
            if (!_worksheets.TryGetValue(sheetName, out var foundSheet))
                throw new KeyNotFoundException($"There isn't a worksheet named '{sheetName}'.");

            return foundSheet;
        }

        public IXLWorksheet Worksheet(Int32 position)
        {
            int wsCount = _worksheets.Values.Count(w => w.Position == position);
            if (wsCount == 0)
                throw new ArgumentException("There isn't a worksheet associated with that position.");

            if (wsCount > 1)
            {
                throw new ArgumentException(
                    "Can't retrieve a worksheet because there are multiple worksheets associated with that position.");
            }

            return _worksheets.Values.Single(w => w.Position == position);
        }

        public IXLWorksheet Add()
        {
            return Add(GetNextWorksheetName());
        }

        public IXLWorksheet Add(Int32 position)
        {
            return Add(GetNextWorksheetName(), position);
        }

        public IXLWorksheet Add(String sheetName)
        {
            ThrowIfUnsupportedSheetHasName(sheetName);
            var sheet = new XLWorksheet(sheetName, _workbook, GetNextSheetId());
            Add(sheetName, sheet);
            sheet._position = _worksheets.Count + _workbook.UnsupportedSheets.Count;
            return sheet;
        }

        public IXLWorksheet Add(String sheetName, Int32 position)
        {
            ThrowIfUnsupportedSheetHasName(sheetName);
            return Add(sheetName, position, GetNextSheetId());
        }

        /// <summary>
        /// Add a sheet that ClosedXML can't load, for example a chart sheet. The save keeps the sheet.
        /// </summary>
        internal void AddUnsupported(XLWorkbook.UnsupportedSheet sheet)
        {
            // A sheet id must be unique in the workbook.
            _nextSheetId = Math.Max(_nextSheetId, sheet.SheetId + 1);
            _workbook.UnsupportedSheets.Add(sheet);
        }

        internal XLWorksheet Add(String sheetName, Int32 position, UInt32 sheetId)
        {
            _worksheets.Values.Where(w => w._position >= position).ForEach(w => w._position += 1);
            _workbook.UnsupportedSheets.Where(w => w.Position >= position).ForEach(w => w.Position += 1);

            // If the loaded sheetId is greater than current, just make sure our next sheetId is even bigger.
            _nextSheetId = Math.Max(_nextSheetId, sheetId + 1);
            var sheet = new XLWorksheet(sheetName, _workbook, sheetId);
            Add(sheetName, sheet);
            sheet._position = position;
            return sheet;
        }

        private void Add(String sheetName, XLWorksheet sheet)
        {
            if (_worksheets.ContainsKey(sheetName))
                throw new ArgumentException(String.Format("A worksheet with the same name ({0}) has already been added.", sheetName), nameof(sheetName));

            _worksheets.Add(sheetName, sheet);

            _workbook.NotifyWorksheetAdded(sheet);
        }

        public void Delete(String sheetName)
        {
            Delete(_worksheets[sheetName].Position);
        }

        /// <summary>
        /// Does the workbook still have the sheet of an element in the package?
        /// </summary>
        internal bool Contains(DocumentFormat.OpenXml.Spreadsheet.Sheet element)
        {
            return _worksheets.Values.Any(sheet => sheet.SheetId == element.SheetId?.Value && sheet.RelId == element.Id?.Value);
        }

        public void Delete(Int32 position)
        {
            int wsCount = _worksheets.Values.Count(w => w.Position == position);
            if (wsCount == 0)
                throw new ArgumentException("There isn't a worksheet associated with that index.");

            if (wsCount > 1)
                throw new ArgumentException(
                    "Can't delete the worksheet because there are multiple worksheets associated with that index.");

            var ws = _worksheets.Values.Single(w => w.Position == position);
            ws.IsDeleted = true;
            var visitor = new DeletedSheetVisitor(ws);
            foreach (var listener in GetWorkbookListeners(_worksheets.Values.Where(sheet => sheet != ws).ToList()))
                listener.OnSheetDeleted(visitor);

            _workbook.NotifyWorksheetDeleting(ws);

            if (!String.IsNullOrWhiteSpace(ws.RelId) && !Deleted.Contains(ws.RelId))
                Deleted.Add(ws.RelId);

            _worksheets.RemoveAll(w => w.Position == position);
            _worksheets.Values.Where(w => w.Position > position).ForEach(w => w._position -= 1);
            _workbook.UnsupportedSheets.Where(w => w.Position > position).ForEach(w => w.Position -= 1);

            ws.Cleanup();
        }

        IEnumerator<IXLWorksheet> IEnumerable<IXLWorksheet>.GetEnumerator()
        {
            return _worksheets.Values.Cast<IXLWorksheet>().GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        public IXLWorksheet Add(DataTable dataTable)
        {
            return Add(dataTable, dataTable.TableName);
        }

        public IXLWorksheet Add(DataTable dataTable, String sheetName)
        {
            return Add(dataTable, sheetName, TableNameGenerator.GetNewTableName(_workbook));
        }

        public IXLWorksheet Add(DataTable dataTable, String sheetName, string tableName)
        {
            // Check the name before the workbook gets the sheet. Data without columns give no table.
            if (tableName is not null && dataTable is { Columns.Count: > 0 })
            {
                XLTable.ThrowIfNameIsNotValid(_workbook, tableName, nameof(tableName));
                XLTable.ThrowIfNameIsUsed(this, tableName, nameof(tableName));
            }

            var ws = Add(sheetName);
            ws.Cell(1, 1).InsertTable(dataTable, tableName);
            return ws;
        }

        public void Add(DataSet dataSet)
        {
            foreach (DataTable t in dataSet.Tables)
                Add(t);
        }

        #endregion IXLWorksheets Members

        public void Rename(String oldSheetName, String newSheetName)
        {
            if (String.IsNullOrWhiteSpace(oldSheetName) || !_worksheets.TryGetValue(oldSheetName, out var ws)) return;

            if (!oldSheetName.Equals(newSheetName, StringComparison.OrdinalIgnoreCase)
                && _worksheets.ContainsKey(newSheetName))
                throw new ArgumentException(String.Format("A worksheet with the same name ({0}) has already been added.", newSheetName), nameof(newSheetName));

            // A file from an earlier version can have two sheets with the same name. A change of case is not a new name.
            if (!XLHelper.SheetComparer.Equals(oldSheetName, newSheetName))
                ThrowIfUnsupportedSheetHasName(newSheetName);

            _worksheets.Remove(oldSheetName);
            Add(newSheetName, ws);

            foreach (var listener in GetWorkbookListeners(_worksheets.Values))
                listener.OnSheetRenamed(oldSheetName, newSheetName);

            // The listeners changed the text of the formulas.
            _workbook.CalcEngine.OnFormulaTextChanged(_workbook);
        }

        /// <summary>
        /// Change the 3D references of all formulas in the workbook after a move of a sheet.
        /// </summary>
        internal void OnSheetMoved(MovedSheetVisitor visitor)
        {
            foreach (var listener in GetWorkbookListeners(_worksheets.Values))
                listener.OnSheetMoved(visitor);
        }

        /// <summary>
        /// Change the structured references of all formulas in the workbook to the new names of a table or of its fields.
        /// </summary>
        internal void OnReferencesRenamed(XLReferenceRename rename)
        {
            foreach (var listener in GetWorkbookListeners(_worksheets.Values))
                listener.OnReferencesRenamed(rename);
        }

        #region Private members

        private IEnumerable<IWorkbookListener> GetWorkbookListeners(IReadOnlyCollection<XLWorksheet> sheets)
        {
            // All components that should be updated when sheet is added/removed or renamed should
            // be enumerated here.
            yield return _workbook.CalcEngine;
            yield return _workbook.PivotCachesInternal;
            yield return _workbook.DrawingReferences;

            foreach (var sheet in sheets)
            {
                yield return sheet.Internals.CellsCollection;
                yield return sheet.Tables;
            }

            foreach (var definedName in _workbook.DefinedNamesInternal)
                yield return definedName;

            foreach (var sheet in _workbook.UnsupportedSheets)
            {
                foreach (var definedName in sheet.DefinedNames)
                    yield return definedName;
            }

            foreach (var sheet in sheets)
            {
                foreach (var definedName in sheet.DefinedNames)
                {
                    yield return definedName;
                }

                yield return sheet.DataValidations;
                yield return sheet.ConditionalFormats;
                yield return sheet.ExtensionRules;

                foreach (var sparklineGroup in sheet.SparklineGroupsInternal)
                    yield return sparklineGroup;
            }
        }

        private String GetNextWorksheetName()
        {
            var worksheetNumber = this.Count + 1;
            var sheetName = $"Sheet{worksheetNumber}";
            while (_worksheets.ContainsKey(sheetName) || HasUnsupportedSheet(sheetName))
            {
                worksheetNumber++;
                sheetName = $"Sheet{worksheetNumber}";
            }
            return sheetName;
        }

        private UInt32 GetNextSheetId() => _nextSheetId++;

        private Boolean HasUnsupportedSheet(String sheetName)
        {
            return _workbook.UnsupportedSheets.Any(s => XLHelper.SheetComparer.Equals(s.Name, sheetName));
        }

        private void ThrowIfUnsupportedSheetHasName(String sheetName)
        {
            if (HasUnsupportedSheet(sheetName))
                throw new ArgumentException($"The workbook already has a sheet with the same name ({sheetName}). The sheet is not a worksheet, for example it is a chart sheet.", nameof(sheetName));
        }

        #endregion Private members
    }
}
