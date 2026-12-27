using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    internal class XLDataValidations : IXLDataValidations, IEnumerable<XLDataValidation>, ISheetListener, IWorkbookListener
    {
        private readonly List<XLDataValidation> _dataValidations = new();
        private readonly XLWorksheet _worksheet;

        public XLDataValidations(XLWorksheet worksheet)
        {
            _worksheet = worksheet ?? throw new ArgumentNullException(nameof(worksheet));
        }

        #region IXLDataValidations Members

        IXLWorksheet IXLDataValidations.Worksheet => _worksheet;

        IXLDataValidation IXLDataValidations.Add(IXLDataValidation dataValidation)
        {
            if (dataValidation == null)
                throw new ArgumentNullException(nameof(dataValidation));

            return Add((XLDataValidation)dataValidation);
        }

        internal XLDataValidation Add(XLDataValidation dv)
        {
            if (dv.Worksheet != _worksheet)
                return CopyFrom(dv);

            // It's possible that it was detached and while detached, it had added some areas?
            // I have a very hard time understanding the use case and intended behavior. This
            // API should be scrapped.
            if (!_dataValidations.Contains(dv))
            {
                // Adding a range can split current one -> clear existing DVs so new one can be
                // added and "one DV per cell" is kept.
                foreach (var area in dv.Areas)
                    Delete(area);

                _dataValidations.Add(dv);
            }

            return dv;
        }

        public Boolean ContainsSingle(IXLRange range)
        {
            Int32 count = 0;
            foreach (var xlDataValidation in _dataValidations.Where(dv => dv.Ranges.Contains(range)))
            {
                count++;
                if (count > 1) return false;
            }

            return count == 1;
        }

        public void Delete(Predicate<IXLDataValidation> predicate)
        {
            var dataValidationsToRemove = _dataValidations.Where(dv => predicate(dv))
                .ToList();

            dataValidationsToRemove.ForEach(Delete);
        }

        /// <summary>
        /// Get all data validation rules applied to ranges that intersect the specified range.
        /// </summary>
        public IEnumerable<IXLDataValidation> GetAllInRange(IXLRangeAddress rangeAddress)
        {
            if (rangeAddress is null || !rangeAddress.IsValid)
                yield break;

            if (rangeAddress.Worksheet != _worksheet)
                yield break;

            var intersectingArea = Area.FromRangeAddress(rangeAddress);
            foreach (var dataValidation in _dataValidations)
            {
                foreach (var area in dataValidation.Areas)
                {
                    if (intersectingArea.Intersects(area))
                    {
                        yield return dataValidation;
                        break;
                    }
                }
            }
        }

        public IEnumerator<XLDataValidation> GetEnumerator()
        {
            return _dataValidations.GetEnumerator();
        }

        IEnumerator<IXLDataValidation> IEnumerable<IXLDataValidation>.GetEnumerator()
        {
            return GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        /// <summary>
        /// Get the data validation rule for the range with the specified address if it exists.
        /// </summary>
        /// <param name="rangeAddress">A range address.</param>
        /// <param name="foundDataValidation">Data validation rule which ranges collection includes the specified
        /// address. The specified range should be fully covered with the data validation rule.
        /// For example, if the rule is applied to ranges A1:A3,C1:C3 then this method will
        /// return True for ranges A1:A3, C1:C2, A2:A3, and False for ranges A1:C3, A1:C1, etc.</param>
        /// <returns>True is the data validation rule was found, false otherwise.</returns>
        public bool TryGet(IXLRangeAddress rangeAddress, [NotNullWhen(true)] out IXLDataValidation? foundDataValidation)
        {
            if (rangeAddress is null || !rangeAddress.IsValid || rangeAddress.Worksheet != _worksheet)
            {
                foundDataValidation = null;
                return false;
            }

            var coveredArea = Area.FromRangeAddress(rangeAddress);
            foreach (var dataValidation in _dataValidations)
            {
                foreach (var area in dataValidation.Areas)
                {
                    if (area.Covers(coveredArea))
                    {
                        foundDataValidation = dataValidation;
                        return true;
                    }
                }
            }

            foundDataValidation = null;
            return false;
        }

        #endregion IXLDataValidations Members

        /// <summary>
        /// Create a new DV with an initial area.
        /// </summary>
        internal XLDataValidation Create(Area area)
        {
            var dv = new XLDataValidation(_worksheet);
            _dataValidations.Add(dv);
            AddArea(dv, area);
            return dv;
        }

        /// <summary>
        /// Create a new DV that is created from another DV from different sheet.
        /// </summary>
        internal XLDataValidation CopyFrom(XLDataValidation original)
        {
            // The areas keep their order, because the formulas are relative to the first cell of the first area.
            var dv = new XLDataValidation(_worksheet) { Areas = original.Areas };
            dv.CopyFrom(original);
            return Add(dv);
        }

        /// <summary>
        /// Create the data validations for a copy of an area. Each copy has only the cells of the copied area. The
        /// copies do not belong to the sheet yet, so the caller can change the target first.
        /// </summary>
        /// <param name="sourceSheet">The sheet of the copied area.</param>
        /// <param name="sourceArea">The copied area.</param>
        /// <param name="targetPoint">The first cell of the copy.</param>
        internal List<XLDataValidation> CreateCopies(XLWorksheet sourceSheet, Area sourceArea, Point targetPoint)
        {
            var copies = new List<XLDataValidation>();
            foreach (var original in sourceSheet.DataValidations._dataValidations)
            {
                if (original.Areas.TryCopyAreaTo(targetPoint, sourceArea, out var targetAreas))
                    copies.Add(new XLDataValidation(_worksheet, original, targetAreas));
            }

            return copies;
        }

        /// <summary>
        /// Remove the data validation from the cells of an area. The other cells keep their data validation.
        /// </summary>
        internal void Delete(Area areaToDelete)
        {
            for (var i = _dataValidations.Count - 1; i >= 0; --i)
            {
                var dataValidation = _dataValidations[i];
                if (!dataValidation.Areas.IntersectsWith(areaToDelete))
                    continue;

                dataValidation.SetAreas(dataValidation.Areas.DeleteWithoutShift(areaToDelete));
                if (dataValidation.Areas.Count == 0)
                    _dataValidations.RemoveAt(i);
            }
        }

        internal void Delete(XLDataValidation dataValidation)
        {
            _dataValidations.Remove(dataValidation);
        }

        /// <summary>
        /// Get the consolidated data validations for a file. This collection and its data validations stay the same, because
        /// the user can have references to them.
        /// </summary>
        internal XLDataValidations GetConsolidated()
        {
            var consolidated = new XLDataValidations(_worksheet);

            // A file can not have a data validation without an area.
            foreach (var dataValidation in _dataValidations.Where(static dv => dv.Areas.Count > 0))
                consolidated._dataValidations.Add(new XLDataValidation(_worksheet, dataValidation, dataValidation.Areas));

            consolidated.Consolidate();
            return consolidated;
        }

        internal void Consolidate()
        {
            // The text of a relative formula depends on the first cell of the rule, so compare the R1C1 formulas.
            var formulas = _dataValidations.ToDictionary(dv => dv, dv => dv.GetFormulasR1C1());
            Func<XLDataValidation, XLDataValidation, bool> areEqual = (dv1, dv2) =>
            {
                return
                    dv1.IgnoreBlanks == dv2.IgnoreBlanks &&
                    dv1.InCellDropdown == dv2.InCellDropdown &&
                    dv1.ShowErrorMessage == dv2.ShowErrorMessage &&
                    dv1.ShowInputMessage == dv2.ShowInputMessage &&
                    dv1.InputTitle == dv2.InputTitle &&
                    dv1.InputMessage == dv2.InputMessage &&
                    dv1.ErrorTitle == dv2.ErrorTitle &&
                    dv1.ErrorMessage == dv2.ErrorMessage &&
                    dv1.ErrorStyle == dv2.ErrorStyle &&
                    dv1.AllowedValues == dv2.AllowedValues &&
                    dv1.Operator == dv2.Operator &&
                    formulas[dv1] == formulas[dv2];
            };

            var rules = _dataValidations.ToList();
            _dataValidations.Clear();

            while (rules.Any())
            {
                var consRule = rules.First();
                _dataValidations.Add(consRule);

                // The user can remove all areas of a rule. Such a rule can not take the areas of other rules, because
                // its formulas have no first cell.
                if (consRule.Areas.Count == 0)
                {
                    rules.RemoveAt(0);
                    continue;
                }

                var similarRules = rules.Where(r => r.Areas.Count > 0 && areEqual(consRule, r)).ToList();
                similarRules.ForEach(r => rules.Remove(r));

                var areas = new XLAreaList(similarRules.SelectMany(dv => dv.Areas).ToList());
                consRule.SetAreas(consRule.GetConsolidatedAreas(areas));
            }
        }

        internal void AddArea(XLDataValidation modifiedDataValidation, Area addedArea)
        {
            // Add an area to modifiedDV. This must be done carefully, because there can be only
            // one DV per cell. Due to this problem, the correspondence area-DV should be managed
            // by the DV collection and this method should be private. Change to private would
            // require change of DV to a nested class + separation of API object, so the method is
            // internal + exception.
            if (!_dataValidations.Contains(modifiedDataValidation))
                throw new ArgumentException("Data validation is not a data validation of this sheet.", nameof(modifiedDataValidation));

            // There can be only one DV per cell. Remove DVs from cells that should now belong
            // to the area and remove DVs without any cells.
            for (var i = _dataValidations.Count - 1; i >= 0; --i)
            {
                var dataValidation = _dataValidations[i];

                // Area could cover whole modifiedDataValidation and could remove the modifiedDV
                // before the addedArea could be added to the modifiedDV. To avoid this, it is not
                // cleared.
                if (dataValidation == modifiedDataValidation || !dataValidation.Areas.IntersectsWith(addedArea))
                    continue;

                dataValidation.SetAreas(dataValidation.Areas.DeleteWithoutShift(addedArea));
                if (dataValidation.Areas.Count == 0)
                {
                    _dataValidations.RemoveAt(i);
                }
            }

            // Ensure the modifiedDV area list contains only disjunct areas to ensure
            // the "one DV per cell" invariant.
            modifiedDataValidation.SetAreas(modifiedDataValidation.Areas.DeleteWithoutShift(addedArea).With(addedArea));
        }

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area area)
        {
            Shift(XLAreaShift.InsertDown(sheet, area));
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area area)
        {
            Shift(XLAreaShift.InsertRight(sheet, area));
        }

        void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedRange)
        {
            Shift(XLAreaShift.DeleteLeft(sheet, deletedRange));
        }

        void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedRange)
        {
            Shift(XLAreaShift.DeleteUp(sheet, deletedRange));
        }

        private void Shift(XLAreaShift shift)
        {
            shift.Shift(_worksheet, _dataValidations);
        }

        void IWorkbookListener.OnSheetRenamed(string oldSheetName, string newSheetName)
        {
            ChangeFormulas(RenameRefModVisitor.ForSheet(oldSheetName, newSheetName));
        }

        void IWorkbookListener.OnSheetDeleted(DeletedSheetVisitor visitor)
        {
            ChangeFormulas(visitor);
        }

        void IWorkbookListener.OnSheetMoved(MovedSheetVisitor visitor)
        {
            ChangeFormulas(visitor);
        }

        void IWorkbookListener.OnReferencesRenamed(XLReferenceRename rename)
        {
            foreach (var dataValidation in _dataValidations)
                dataValidation.RenameReferences(rename);
        }

        private void ChangeFormulas(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod)
        {
            foreach (var dataValidation in _dataValidations)
            {
                var origin = dataValidation.Areas.Count > 0 ? dataValidation.Areas[0].FirstPoint : new Point(1, 1);
                dataValidation.ModifyFormulas(_worksheet.Name, origin, refMod);
            }
        }
    }
}
