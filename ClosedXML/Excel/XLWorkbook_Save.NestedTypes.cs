using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ClosedXML.Excel.Formatting;
using DocumentFormat.OpenXml.Packaging;

namespace ClosedXML.Excel
{
    public partial class XLWorkbook
    {
        #region Nested type: SaveContext

        internal sealed class SaveContext
        {
            public SaveContext()
            {
                RelIdGenerator = new RelIdGenerator();
                TableNames = new HashSet<String>(XLHelper.NameComparer);
                PivotSourceCacheId = 0;
            }

            public RelIdGenerator RelIdGenerator { get; }

            /// <summary>
            /// The actions that make the workbook agree with the saved package. Do them after the last step that can fail. A package
            /// in place is the source also after a save that fails, except a package with slicers.
            /// </summary>
            public List<Action> SourceActions { get; } = [];

            /// <summary>
            /// The actions that make the workbook agree with its source again. Do them only after a failed save to a
            /// different package.
            /// </summary>
            public List<Action> UndoActions { get; } = [];

            /// <summary>
            /// The slicer caches without a slicer, and the slicer caches of the table columns and the pivot tables that the workbook
            /// no longer has.
            /// </summary>
            public IReadOnlyList<SlicerCachePart> SlicerCachesToDelete { get; set; } = [];

            /// <summary>
            /// The timeline caches without a pivot table or without a timeline. The save deletes them, their timelines and the
            /// shapes of the timelines.
            /// </summary>
            public IReadOnlyList<TimeLineCachePart> TimelineCachesToDelete { get; set; } = [];

            /// <summary>
            /// The defined names of the slicer caches and the timeline caches to delete. The save does not write them.
            /// </summary>
            public HashSet<string> DefinedNamesToDelete { get; } = new(XLHelper.NameComparer);

            /// <summary>
            /// The number of changes that the links of some pictures already have, for each drawing part. The key of a picture is the id of its
            /// shape. The other pictures and shapes have none of the changes.
            /// </summary>
            public Dictionary<OpenXmlPart, Dictionary<UInt32, Int32>> PictureLinkChangeCounts { get; } = [];

            /// <summary>
            /// The parts of the worksheets that already have the new links of their controls.
            /// </summary>
            public HashSet<OpenXmlPart> PartsWithNewControlLinks { get; } = [];

            /// <summary>
            /// The part of a new sheet that the save writes now. The value is null, if the sheet has a complete part.
            /// </summary>
            public WorksheetPart? IncompleteSheetPart { get; set; }

            /// <summary>
            /// A map of number format to a number format id for saved file. It contains all number
            /// formats from the file, all number formats used in the application (styles, pivot
            /// tables, dxf) and all predefined formats.
            /// </summary>
            internal Dictionary<string, int> NumberFormatMap = new();

            internal Dictionary<XLFontFormatValue, int> FontMap = new();

            internal Dictionary<XLCellFormatValue, uint> FormatMap = new();

            internal Dictionary<XLDxfValue, uint> DxfMap = new();

            /// <summary>
            /// The priorities of the conditional formats in the saved file. The part of a pivot table must have the same
            /// priority as the rule in the sheet part.
            /// </summary>
            internal Dictionary<XLConditionalFormat, int> ConditionalFormatPriorities { get; } = new(ReferenceEqualityComparer.Instance);

            /// <summary>
            /// The priorities of the conditional formats in the extension lists of the sheets. The key has the id of the rule in
            /// upper case. The extension of a pivot table must have the same priority.
            /// </summary>
            internal Dictionary<(IXLWorksheet Sheet, string RuleId), int> ExtensionRulePriorities { get; } = new();

            /// <summary>
            /// The new values of <c>x14:pivotCacheDefinition/@pivotCacheId</c>. A pivot cache gets one, if a slicer or a timeline starts
            /// to use it and the cache has no id.
            /// </summary>
            internal Dictionary<XLPivotCache, uint> PivotCacheIds { get; } = new();

            /// <summary>
            /// The ids of the worksheets with a selected tab.
            /// </summary>
            internal HashSet<uint> SelectedTabs { get; } = new();

            /// <summary>
            /// The value of the <c>cm</c> attribute for a cell with a dynamic array formula. It is <c>null</c> when the
            /// workbook has no such formula.
            /// </summary>
            internal uint? DynamicArrayMetaIndex { get; set; }

            /// <summary>
            /// The names of the saved tables. Excel compares table names without case.
            /// </summary>
            public HashSet<string> TableNames { get; private set; }

            /// <summary>
            /// The names of all tables in the workbook. The save makes this set only when it must
            /// rename a table.
            /// </summary>
            public HashSet<string>? WorkbookTableNames { get; set; }

            /// <summary>
            /// A free id that can be used by the workbook to reference to a pivot cache.
            /// The <c>PivotCaches</c> element in a workbook connects the parts with pivot
            /// cache parts.
            /// </summary>
            public uint PivotSourceCacheId { get; set; }

            /// <summary>
            /// A map of shared string ids. The index is the actual index from sharedStringId and
            /// value is an mapped stringId to write to a file. The mapped stringId has no gaps
            /// between ids.
            /// </summary>
            public List<int> SstMap { get; set; } = new();

            /// <summary>
            /// The ids of the names in the shared string table of the file, for the header cells of tables with a formula.
            /// </summary>
            internal Dictionary<SheetPoint, int> HeaderCellsWithFormula { get; } = new();

            internal int GetSharedStringId(XLCell xlCell, string text)
            {
                var sharedStringId = SstMap[xlCell.MemorySstId];
                if (sharedStringId < 0)
                {
                    throw new UnreachableException($"Unable to find text '{text}' in shared string table for cell {xlCell.Point}. " +
                                                   "That likely means reference counting is broken. As a stop-gap, try to set the " +
                                                   "text value to an unused cell to increase number of references for the text.");
                }

                return sharedStringId;
            }

            /// <summary>
            /// Get id of number format that is going to be actually saved to database.
            /// </summary>
            internal int? GetNumberFormatId(string? numberFormat)
            {
                if (numberFormat is null)
                    return null;

                return NumberFormatMap[numberFormat];
            }

            internal int GetFontId(XLFontFormatValue font)
            {
                return FontMap[font];
            }

            internal uint GetDxfId(XLDxfValue dxf)
            {
                return DxfMap[dxf];
            }

            internal uint GetStyleId(XLCellFormatValue? format)
            {
                return format is not null ? FormatMap[format] : 0;
            }
        }

        #endregion Nested type: SaveContext

        #region Nested type: RelType

        internal enum RelType
        {
            Workbook//, Worksheet
        }

        #endregion Nested type: RelType

        #region Nested type: RelIdGenerator

        internal sealed class RelIdGenerator
        {
            private readonly Dictionary<RelType, HashSet<String>> _relIds = new();

            public void AddValues(IEnumerable<String> values, RelType relType)
            {
                if (!_relIds.TryGetValue(relType, out var set))
                {
                    set = new HashSet<string>();
                    _relIds.Add(relType, set);
                }

                set.UnionWith(values);
            }

            /// <summary>
            /// Add all existing rel ids present on the parts or workbook to the generator, so they are not duplicated again.
            /// </summary>
            public void AddExistingValues(WorkbookPart workbookPart, XLWorkbook xlWorkbook)
            {
                AddValues(workbookPart.Parts.Select(p => p.RelationshipId), RelType.Workbook);
                AddValues(xlWorkbook.WorksheetsInternal.Cast<XLWorksheet>().Where(ws => !String.IsNullOrWhiteSpace(ws.RelId)).Select(ws => ws.RelId).OfType<string>(), RelType.Workbook);
                AddValues(xlWorkbook.WorksheetsInternal.Cast<XLWorksheet>().Where(ws => !String.IsNullOrWhiteSpace(ws.LegacyDrawingId)).Select(ws => ws.LegacyDrawingId).OfType<string>(), RelType.Workbook);
                AddValues(xlWorkbook.WorksheetsInternal
                    .Cast<XLWorksheet>()
                    .SelectMany(ws => ws.Tables.Cast<XLTable>())
                    .Where(t => !String.IsNullOrWhiteSpace(t.RelId))
                    .Select(t => t.RelId).OfType<string>(), RelType.Workbook);

                // After a failed save, a pivot table can have the id of a part that does not exist. A new part must not get this id.
                AddValues(xlWorkbook.WorksheetsInternal
                    .Cast<XLWorksheet>()
                    .SelectMany<XLWorksheet, XLPivotTable>(ws => ws.PivotTables)
                    .Select(pt => pt.RelId).OfType<string>(), RelType.Workbook);
                AddValues(xlWorkbook.PivotCachesInternal
                    .Select<XLPivotCache, string?>(pc => pc.WorkbookCacheRelId).OfType<string>(), RelType.Workbook);

                foreach (var xlWorksheet in xlWorkbook.WorksheetsInternal.Cast<XLWorksheet>())
                {
                    // if the worksheet is a new one, it doesn't have RelId yet.
                    if (string.IsNullOrEmpty(xlWorksheet.RelId) || !workbookPart.TryGetPartById(xlWorksheet.RelId, out var part))
                        continue;

                    var worksheetPart = (WorksheetPart)part;
                    AddRelationshipIds(worksheetPart);
                    if (worksheetPart.DrawingsPart != null)
                        AddRelationshipIds(worksheetPart.DrawingsPart);
                }

                void AddRelationshipIds(OpenXmlPart part)
                {
                    AddValues(part.Parts.Select(p => p.RelationshipId), RelType.Workbook);
                    AddValues(part.HyperlinkRelationships.Select(r => r.Id), RelType.Workbook);
                    AddValues(part.ExternalRelationships.Select(r => r.Id), RelType.Workbook);
                    AddValues(part.DataPartReferenceRelationships.Select(r => r.Id), RelType.Workbook);
                }
            }

            public String GetNext(RelType relType)
            {
                if (!_relIds.TryGetValue(relType, out var set))
                {
                    set = new HashSet<String>();
                    _relIds.Add(relType, set);
                }

                var id = set.Count + 1;
                while (true)
                {
                    var relId = String.Concat("rId", id);
                    if (!set.Contains(relId))
                    {
                        set.Add(relId);
                        return relId;
                    }
                    id++;
                }
            }
        }

        #endregion Nested type: RelIdGenerator
    }
}
