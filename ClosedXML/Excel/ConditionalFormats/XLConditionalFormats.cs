using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// A container for conditional formatting of a <see cref="XLWorksheet"/>. It contains
    /// a collection of <see cref="XLConditionalFormat"/>. Doesn't contain pivot table formats,
    /// they are in pivot table <see cref="XLPivotTable.ConditionalFormats"/>,
    /// </summary>
    internal class XLConditionalFormats : IXLConditionalFormats, IEnumerable<XLConditionalFormat>, ISheetListener, IWorkbookListener
    {
        private protected readonly XLWorksheet _worksheet;
        private readonly List<XLConditionalFormat> _conditionalFormats = new();

        private static readonly List<XLConditionalFormatType> CFTypesExcludedFromConsolidation = new()
        {
            XLConditionalFormatType.DataBar,
            XLConditionalFormatType.ColorScale,
            XLConditionalFormatType.IconSet,
            XLConditionalFormatType.Top10,
            XLConditionalFormatType.AboveAverage,
            XLConditionalFormatType.IsDuplicate,
            XLConditionalFormatType.IsUnique
        };

        /// <summary>
        /// Can two rules with the same formulas and formats be one rule? A color scale, for example, uses the values of all its cells.
        /// </summary>
        private protected static bool CanJoin(XLConditionalFormat format)
        {
            return !CFTypesExcludedFromConsolidation.Contains(format.ConditionalFormatType) && format.HasOnlyValidFormulas();
        }

        public XLConditionalFormats(XLWorksheet worksheet)
        {
            _worksheet = worksheet;
        }

        public void Add(IXLConditionalFormat conditionalFormat)
        {
            var addedCf = (XLConditionalFormat)conditionalFormat;
            _conditionalFormats.Add(addedCf);
            if (addedCf.FormatValue is { } dxf)
                _worksheet.Workbook.Styles.RegisterDxFormat(dxf);
        }

        public IEnumerator<XLConditionalFormat> GetEnumerator()
        {
            return _conditionalFormats.GetEnumerator();
        }

        IEnumerator<IXLConditionalFormat> IEnumerable<IXLConditionalFormat>.GetEnumerator()
        {
            return GetEnumerator();
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        public void Remove(Predicate<IXLConditionalFormat> predicate)
        {
            _conditionalFormats.RemoveAll(predicate);
        }

        public void RemoveAll()
        {
            _conditionalFormats.Clear();
        }

        /// <summary>
        /// Reorders the according to original priority. Done during load process
        /// </summary>
        public void ReorderAccordingToOriginalPriority()
        {
            var reorderedFormats = _conditionalFormats.OrderBy(cf => cf.Priority).ToList();
            _conditionalFormats.Clear();
            _conditionalFormats.AddRange(reorderedFormats);
        }

        /// <summary>
        /// Clear conditional formats in the <paramref name="area"/>. Split if necessary, remove if
        /// conditional format has no area left.
        /// </summary>
        internal void Clear(Area area)
        {
            for (var i = _conditionalFormats.Count - 1; i >= 0; --i)
            {
                var conditionalFormat = _conditionalFormats[i];
                if (!conditionalFormat.Areas.IntersectsWith(area))
                    continue;

                var remainingAreas = conditionalFormat.Areas.Excluding(area);
                if (remainingAreas.Count > 0)
                {
                    conditionalFormat.SetAreas(remainingAreas);
                }
                else
                {
                    _conditionalFormats.RemoveAt(i);
                }
            }
        }

        /// <summary>
        /// Create the conditional formats for a copy of an area. The copies do not belong to the sheet yet, so the
        /// caller can change the target first. The priorities give the order of the copies.
        /// </summary>
        /// <param name="source">The conditional formats of the sheet with the copied area.</param>
        /// <param name="sourceArea">The copied area.</param>
        /// <param name="targetPoint">The first cell of the copy.</param>
        internal List<XLConditionalFormat> CreateCopies(XLConditionalFormats source, Area sourceArea, Point targetPoint)
        {
            var copies = new List<XLConditionalFormat>();
            var priority = 0;
            foreach (var original in source._conditionalFormats)
            {
                // A new format has the priority 0, but it is after the previous formats.
                priority = Math.Max(priority, original.Priority);
                if (original.Areas.TryCopyAreaTo(targetPoint, sourceArea, out var targetAreas))
                    copies.Add(new XLConditionalFormat(_worksheet, original, targetAreas) { Priority = priority });
            }

            return copies;
        }

        /// <summary>
        /// Raise a priority that is lower than the priority of the previous format, so that the priorities have the order of the
        /// formats.
        /// </summary>
        /// <returns>The last priority.</returns>
        internal int RaisePriorities()
        {
            var lastPriority = 0;
            foreach (var conditionalFormat in _conditionalFormats)
            {
                if (conditionalFormat.Priority < lastPriority)
                    conditionalFormat.Priority = lastPriority;

                lastPriority = conditionalFormat.Priority;
            }

            return lastPriority;
        }

        /// <summary>
        /// Copy the formats of a cell to a different cell of this sheet. The formats also get the area of the target cell.
        /// </summary>
        internal void CopyCell(Point sourcePoint, Point targetPoint)
        {
            foreach (var format in _conditionalFormats)
            {
                if (!format.Areas.TryCopyAreaTo(targetPoint, sourcePoint, out var targetAreas))
                    continue;

                foreach (var targetArea in targetAreas)
                {
                    if (!format.Areas.Any(area => area.Covers(targetArea)))
                        format.Areas = format.Areas.With(targetArea);
                }
            }
        }

        /// <summary>
        /// Get the consolidated formats for a file. This collection and its formats stay the same, because the user can have
        /// references to the formats and to their styles.
        /// </summary>
        /// <param name="otherRules">The rules that are not in this collection. See <see cref="Consolidate"/>.</param>
        internal XLConditionalFormats GetConsolidated(IReadOnlyList<(int Priority, XLAreaList Areas)> otherRules)
        {
            var consolidated = new XLConditionalFormats(_worksheet);
            consolidated._conditionalFormats.AddRange(_conditionalFormats);
            consolidated.Consolidate(otherRules);
            return consolidated;
        }

        /// <summary>
        /// The method consolidate the same conditional formats, which are located in adjacent ranges.
        /// </summary>
        /// <param name="otherRules">
        /// The rules that are not in this collection, for example the rules of the pivot tables, sorted by the priority.
        /// They share the priorities with the formats of this collection. If a rule has the priority of a format, the
        /// rule is after the format.
        /// </param>
        internal void Consolidate(IReadOnlyList<(int Priority, XLAreaList Areas)>? otherRules = null)
        {
            otherRules ??= [];
            var otherRuleIndex = 0;
            var formats = _conditionalFormats
                .Where(cf => cf.Ranges.Any())
                .ToList();
            _conditionalFormats.Clear();

            // The comparison of two formats is slow, so give the same id to equal formats. A format that must stay as
            // it is has no id.
            var formatIds = new Dictionary<XLConditionalFormat, int>(XLConditionalFormat.NoRangeComparer);
            var ids = new List<int?>(formats.Count);
            var remainingCounts = new List<int>();
            foreach (var format in formats)
            {
                if (!CanJoin(format))
                {
                    ids.Add(null);
                    continue;
                }

                // The hash code converts the formulas, so calculate it only one time.
                ref var id = ref CollectionsMarshal.GetValueRefOrAddDefault(formatIds, format, out var exists);
                if (!exists)
                {
                    id = remainingCounts.Count;
                    remainingCounts.Add(0);
                }

                ids.Add(id);
                remainingCounts[id]++;
            }

            while (formats.Count > 0)
            {
                var format = formats[0];
                if (ids[0] is { } formatId)
                {
                    var sameFormatCount = --remainingCounts[formatId];
                    while (otherRuleIndex < otherRules.Count && otherRules[otherRuleIndex].Priority < format.Priority)
                        otherRuleIndex++;

                    var (rulesToConsolidate, areasWithSameFormat) = GetConsolidatableRules(formats, ids, sameFormatCount, otherRules, otherRuleIndex);
                    var consolidatedAreas = format.GetConsolidatedAreas(areasWithSameFormat);
                    var consolidatedCf = new XLConditionalFormat(_worksheet, format, consolidatedAreas)
                    {
                        Priority = format.Priority
                    };

                    // Remove consolidated formats
                    rulesToConsolidate.Reverse();
                    foreach (var consolidatedRuleIndex in rulesToConsolidate)
                    {
                        remainingCounts[formatId]--;
                        formats.RemoveAt(consolidatedRuleIndex);
                        ids.RemoveAt(consolidatedRuleIndex);
                    }

                    format = consolidatedCf;
                }

                _conditionalFormats.Add(format);
                formats.RemoveAt(0);
                ids.RemoveAt(0);
            }
        }

        private static (List<int> RulesToConsolidate, XLAreaList AreaList) GetConsolidatableRules(List<XLConditionalFormat> conditionalFormats, List<int?> ids, int sameFormatCount,
            IReadOnlyList<(int Priority, XLAreaList Areas)> otherRules, int otherRuleIndex)
        {
            var rule = conditionalFormats[0];
            var sameFormatAreas = new BoundedAreas();
            sameFormatAreas.AddRange(rule.Areas);
            var differentFormatAreas = new BoundedAreas();

            // The ids to the list must be in the ascending order
            var rulesToConsolidate = new List<int>();
            for (int i = 1; i < conditionalFormats.Count && rulesToConsolidate.Count < sameFormatCount; ++i)
            {
                var candidateRule = conditionalFormats[i];

                // The rules of other collections that are before the candidate rule also have a different format.
                var isInterrupted = false;
                for (; otherRuleIndex < otherRules.Count && otherRules[otherRuleIndex].Priority < candidateRule.Priority; ++otherRuleIndex)
                {
                    var otherAreas = otherRules[otherRuleIndex].Areas;
                    isInterrupted |= sameFormatAreas.IntersectsWith(otherAreas);
                    differentFormatAreas.AddRange(otherAreas);
                }

                if (isInterrupted)
                    break;

                if (differentFormatAreas.IntersectsWith(candidateRule.Areas))
                {
                    // We reached a rule intersecting any of captured ranges. Stop for not breaking the priorities.
                    break;
                }

                var isSameFormat = ids[i] == ids[0];
                if (isSameFormat)
                {
                    // We reached a rule that has same format as the consolidated rule and doesn't intersect different
                    // format areas. We can consolidate the candidate rule with the rule without potentially breaking
                    // any rule with a priority between rule and candidate rule.
                    sameFormatAreas.AddRange(candidateRule.Areas);
                    rulesToConsolidate.Add(i);
                    continue;
                }

                if (sameFormatAreas.IntersectsWith(candidateRule.Areas))
                {
                    // We reached a rule that has different format and intersects area to be consolidated. That means
                    // it's not possible to consolidate any subsequent rule, because it could break this one, and
                    // consolidation must stop here.
                    break;
                }

                // The most common case: The candidate rule has a different format and doesn't intersect the sameFormatAreas
                // The format thus must be added to the differentFormatAreas, because it can interrupt subsequent rules.
                differentFormatAreas.AddRange(candidateRule.Areas);
            }

            return (rulesToConsolidate, new XLAreaList(sameFormatAreas.Items));
        }

        /// <summary>
        /// Areas with the smallest area that contains all of them. Most rules are outside of it, so a search does not
        /// compare them with each area.
        /// </summary>
        private sealed class BoundedAreas
        {
            private Area? _bounds;

            internal List<Area> Items { get; } = [];

            internal void AddRange(XLAreaList areas)
            {
                foreach (var area in areas)
                {
                    Items.Add(area);
                    _bounds = _bounds?.Range(area) ?? area;
                }
            }

            internal bool IntersectsWith(XLAreaList areas)
            {
                foreach (var area in areas)
                {
                    if (_bounds is { } bounds && bounds.Intersects(area) && Items.Any(item => item.Intersects(area)))
                        return true;
                }

                return false;
            }
        }

        #region ISheetListener

        void ISheetListener.OnInsertAreaAndShiftDown(XLWorksheet sheet, Area insertedArea)
        {
            Shift(XLAreaShift.InsertDown(sheet, insertedArea));
        }

        void ISheetListener.OnInsertAreaAndShiftRight(XLWorksheet sheet, Area insertedArea)
        {
            Shift(XLAreaShift.InsertRight(sheet, insertedArea));
        }

        void ISheetListener.OnDeleteAreaAndShiftLeft(XLWorksheet sheet, Area deletedArea)
        {
            Shift(XLAreaShift.DeleteLeft(sheet, deletedArea));
        }

        void ISheetListener.OnDeleteAreaAndShiftUp(XLWorksheet sheet, Area deletedArea)
        {
            Shift(XLAreaShift.DeleteUp(sheet, deletedArea));
        }

        private void Shift(XLAreaShift shift)
        {
            shift.Shift(_worksheet, _conditionalFormats);
            shift.ShiftFormulasOfOtherSheet(_worksheet, GetPivotTableFormats());
        }

        #endregion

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
            ChangeFormats((format, origin) => format.RenameReferences(rename, _worksheet, origin));
        }

        private void ChangeFormulas(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod)
        {
            ChangeFormats((format, origin) => format.ModifyFormulas(_worksheet.Name, origin, refMod));
        }

        private void ChangeFormats(Action<XLConditionalFormat, Point> change)
        {
            foreach (var conditionalFormat in _conditionalFormats.Concat(GetPivotTableFormats()))
            {
                var origin = conditionalFormat.Areas.Count > 0 ? conditionalFormat.Areas[0].FirstPoint : new Point(1, 1);
                change(conditionalFormat, origin);
            }
        }

        /// <summary>
        /// Get the formats of the pivot tables of the sheet. Their formulas can also refer to any worksheet.
        /// </summary>
        private protected virtual IEnumerable<XLConditionalFormat> GetPivotTableFormats()
        {
            // Two elements of the pivot tables can use the same format, but a change must apply to a formula only one time.
            return _worksheet.PivotTables
                .SelectMany<XLPivotTable, XLConditionalFormat>(pivotTable => pivotTable.ConditionalFormats.Select(cf => cf.Format))
                .Distinct();
        }
    }
}
