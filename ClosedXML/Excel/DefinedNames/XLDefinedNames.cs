using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// A collection of a named ranges, either for workbook or for worksheet.
    /// </summary>
    internal class XLDefinedNames : IXLDefinedNames, IEnumerable<XLDefinedName>, ISheetListener
    {
        private readonly Dictionary<String, XLDefinedName> _namedRanges = new(XLHelper.NameComparer);

        internal XLWorkbook Workbook { get; }

        internal XLWorksheet? Worksheet { get; }

        /// <summary>
        /// The name of the sheet with the names, also of a chart sheet. It is <c>null</c> for the scope of the workbook.
        /// </summary>
        internal string? SheetName => Worksheet?.Name ?? _unsupportedSheetName;

        /// <summary>
        /// The name of a sheet that ClosedXML can't load. The name of such a sheet does not change.
        /// </summary>
        private readonly string? _unsupportedSheetName;

        internal XLNamedRangeScope Scope { get; }

        public XLDefinedNames(XLWorksheet worksheet)
            : this(worksheet.Workbook)
        {
            Worksheet = worksheet;
            Scope = XLNamedRangeScope.Worksheet;
        }

        /// <param name="workbook">The workbook with the names.</param>
        /// <param name="unsupportedSheetName">The name of the sheet, if ClosedXML can't load the sheet with the names.</param>
        public XLDefinedNames(XLWorkbook workbook, string? unsupportedSheetName = null)
        {
            Workbook = workbook;
            _unsupportedSheetName = unsupportedSheetName;
            Scope = XLNamedRangeScope.Workbook;
        }

        #region IXLNamedRanges Members

        [Obsolete]
        IXLDefinedName IXLDefinedNames.NamedRange(String name) => DefinedName(name);

        IXLDefinedName IXLDefinedNames.DefinedName(String name) => DefinedName(name);

        internal XLDefinedName DefinedName(String name)
        {
            if (_namedRanges.TryGetValue(name, out var range))
                return range;

            throw new KeyNotFoundException($"Name {name} not found.");
        }

        public IXLDefinedName Add(String name, String rangeAddress)
        {
            return Add(name, rangeAddress, null);
        }

        public IXLDefinedName Add(String name, IXLRange range)
        {
            return Add(name, range, null);
        }

        public IXLDefinedName Add(String name, IXLRanges ranges)
        {
            return Add(name, ranges, null);
        }

        public IXLDefinedName Add(String name, String rangeAddress, String? comment)
        {
            return Add(name, rangeAddress, comment, validateName: true, validateRangeAddress: true);
        }

        /// <summary>
        /// Adds the specified range name.
        /// </summary>
        /// <param name="name">Name of the range.</param>
        /// <param name="rangeAddress">The range address.</param>
        /// <param name="comment">The comment.</param>
        /// <param name="validateName">if set to <c>true</c> validates the name.</param>
        /// <param name="validateRangeAddress">if set to <c>true</c> range address will be checked for validity.</param>
        /// <exception cref="NotSupportedException"></exception>
        /// <exception cref="ArgumentException">
        /// For named ranges in the workbook scope, specify the sheet name in the reference.
        /// </exception>
        internal IXLDefinedName Add(String name, String rangeAddress, String? comment, Boolean validateName, Boolean validateRangeAddress)
        {
            // When loading named ranges from an existing file, we do not validate the range address or name.
            if (validateRangeAddress)
            {
                var match = XLHelper.NamedRangeReferenceRegex.Match(rangeAddress);

                if (!match.Success)
                {
                    if (XLHelper.IsValidRangeAddress(rangeAddress))
                    {
                        IXLRange? range;
                        if (Scope == XLNamedRangeScope.Worksheet)
                            range = Worksheet!.Range(rangeAddress);
                        else if (Scope == XLNamedRangeScope.Workbook)
                            range = Workbook.Range(rangeAddress);
                        else
                            throw new NotSupportedException($"Scope {Scope} is not supported");

                        if (range == null)
                            throw new ArgumentException(string.Format(
                                "The range address '{0}' for the named range '{1}' is not a valid range.", rangeAddress,
                                name));

                        var rangeText = range.ToString()!;
                        if (Scope == XLNamedRangeScope.Workbook || !XLHelper.NamedRangeReferenceRegex.Match(rangeText).Success)
                            throw new ArgumentException(
                                "For named ranges in the workbook scope, specify the sheet name in the reference.");

                        rangeAddress = rangeText;
                    }
                }
            }

            return Add(name, new XLDefinedName(this, name, validateName, rangeAddress, comment, isUserText: validateRangeAddress));
        }

        public IXLDefinedName Add(String name, IXLRange range, String? comment)
        {
            var ranges = new XLRanges(Workbook) { range };
            return Add(name, ranges, comment);
        }

        public IXLDefinedName Add(String name, IXLRanges ranges, String? comment)
        {
            var formula = string.Join(",", ranges.Select(r => r.RangeAddress.ToStringFixed(XLReferenceStyle.A1, true)));
            return Add(name, new XLDefinedName(this, name, true, formula, comment, isUserText: false));
        }

        internal XLDefinedName Add(String name, XLDefinedName namedRange)
        {
            _namedRanges.Add(name, namedRange);
            OnChanged(name);
            return namedRange;
        }

        public void Delete(String rangeName)
        {
            if (_namedRanges.Remove(rangeName))
                OnChanged(rangeName);
        }

        public void Delete(Int32 rangeIndex)
        {
            Delete(_namedRanges.ElementAt(rangeIndex).Key);
        }

        public void DeleteAll()
        {
            var names = _namedRanges.Keys.ToList();
            _namedRanges.Clear();
            names.ForEach(OnChanged);
        }

        /// <summary>
        /// Call after a change of a name or of its formula. The formulas that use the name become dirty.
        /// </summary>
        internal void OnChanged(String name) => Workbook.CalcEngine.OnNameChanged(Worksheet, name);

        /// <summary>
        /// Call after a rename of a name. The formulas that use the old name get the new one.
        /// </summary>
        internal void OnRenamed(String oldName, String newName)
        {
            // A new sheet can have the name of the deleted sheet.
            if (Worksheet is { IsDeleted: true })
                return;

            Workbook.WorksheetsInternal.OnReferencesRenamed(new XLNameRename(Workbook, Worksheet, oldName, newName));
            Workbook.CalcEngine.OnFormulaTextChanged(Workbook);
        }

        /// <summary>
        /// Returns a subset of named ranges that do not have invalid references.
        /// </summary>
        public IEnumerable<IXLDefinedName> ValidNamedRanges()
        {
            return _namedRanges.Values.Where(nr => nr.IsValid);
        }

        /// <summary>
        /// Returns a subset of named ranges that do have invalid references.
        /// </summary>
        public IEnumerable<IXLDefinedName> InvalidNamedRanges()
        {
            return _namedRanges.Values.Where(nr => !nr.IsValid);
        }

        #endregion IXLNamedRanges Members

        IEnumerator<XLDefinedName> IEnumerable<XLDefinedName>.GetEnumerator() => GetEnumerator();

        IEnumerator<IXLDefinedName> IEnumerable<IXLDefinedName>.GetEnumerator() => GetEnumerator();

        public Dictionary<string, XLDefinedName>.ValueCollection.Enumerator GetEnumerator()
        {
            return _namedRanges.Values.GetEnumerator();
        }

        #region IEnumerable Members

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        #endregion IEnumerable Members

        public Boolean TryGetValue(String name, [NotNullWhen(true)] out IXLDefinedName? definedName)
        {
            if (TryGetScopedValue(name, out var sheetDefinedName))
            {
                definedName = sheetDefinedName;
                return true;
            }

            definedName = Scope == XLNamedRangeScope.Workbook
                ? Workbook.DefinedName(name)
                : null;

            return definedName is not null;
        }

        internal Boolean TryGetScopedValue(String name, [NotNullWhen(true)] out XLDefinedName? definedName)
        {
            if (_namedRanges.TryGetValue(name, out definedName))
            {
                return true;
            }

            return false;
        }

        public Boolean Contains(String name)
        {
            if (_namedRanges.ContainsKey(name)) return true;

            if (Scope == XLNamedRangeScope.Workbook)
                return Workbook.DefinedName(name) is not null;
            else
                return false;
        }

        #region ISheetListner

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
        {
            var insertedBookArea = new SheetArea(sheet.Name, insertedArea);
            var refMod = new ReferenceShiftOnInsertRefModVisitor(insertedBookArea, true);
            ShiftReferences(refMod);
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
        {
            var insertedBookArea = new SheetArea(sheet.Name, insertedArea);
            var refMod = new ReferenceShiftOnInsertRefModVisitor(insertedBookArea, false);
            ShiftReferences(refMod);
        }

        void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
        {
            var deletedBookArea = new SheetArea(sheet.Name, deletedArea);
            var refMod = new ReferenceShiftOnDeleteRefModVisitor(deletedBookArea, XLShiftDeletedCells.ShiftCellsLeft);
            ShiftReferences(refMod);
        }

        void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
        {
            var deletedBookArea = new SheetArea(sheet.Name, deletedArea);
            var refMod = new ReferenceShiftOnDeleteRefModVisitor(deletedBookArea, XLShiftDeletedCells.ShiftCellsUp);
            ShiftReferences(refMod);
        }

        private void ShiftReferences(CopyVisitor refMod)
        {
            foreach (var definedName in _namedRanges.Values)
            {
                var nameFormula = definedName.RefersTo;

                // Defined name formula should never rely on a context info. Formula should contain
                // only absolute references with a sheet -> use empty sheet that should never match
                // and the cell point is thus never used and can be left at A1.
                var shiftedFormula = FormulaConverter.ModifyA1(nameFormula, string.Empty, 1, 1, refMod);
                definedName.WriteFormula(shiftedFormula);
            }
        }
        #endregion
    }
}
