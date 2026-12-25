using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static ClosedXML.Excel.XLWorkbook;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The formats of the pivot tables that are not on a worksheet. Their parts belong to the workbook part, and the workbook does
    /// not have the pivot tables. A save keeps the parts, but it gives new ids to the number formats and to the differential
    /// formats. Thus the class reads the formats at the load, and it writes their new ids at each save.
    /// </summary>
    internal sealed class PivotTablesWithoutWorksheet
    {
        internal static readonly PivotTablesWithoutWorksheet Empty = new([]);

        private readonly IReadOnlyList<PivotTableFormats> _pivotTables;

        private PivotTablesWithoutWorksheet(IReadOnlyList<PivotTableFormats> pivotTables)
        {
            _pivotTables = pivotTables;
        }

        internal static PivotTablesWithoutWorksheet Load(WorkbookPart workbookPart, XLWorkbookStyles styles)
        {
            var pivotTables = new List<PivotTableFormats>();
            var worksheetPivotTables = workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).ToHashSet();
            foreach (var part in workbookPart.GetPartsOfType<PivotTablePart>().Distinct())
            {
                // The model of a pivot table on a worksheet has the formats.
                if (part.PivotTableDefinition is not { } definition || worksheetPivotTables.Contains(part))
                    continue;

                var numberFormats = GetNumberFormatElements(definition)
                    .Select(element => PivotTableCacheDefinitionPartReader.GetNumberFormat(GetNumberFormatId(element), styles))
                    .ToList();
                var dxfs = GetFormats(definition)
                    .Select(format => format.FormatId?.Value is <= int.MaxValue and var id ? styles.DifferentialFormats.GetValueOrDefault((int)id) : null)
                    .ToList();
                pivotTables.Add(new PivotTableFormats(workbookPart.GetIdOfPart(part), numberFormats, dxfs));
            }

            return pivotTables.Count > 0 ? new PivotTablesWithoutWorksheet(pivotTables) : Empty;
        }

        /// <summary>
        /// Add the formats to the used formats, so the save writes them to the styles.
        /// </summary>
        internal void AddUsedFormats(HashSet<XLNumberFormat> usedNumberFormats, HashSet<XLDxfValue> usedDxfs)
        {
            foreach (var pivotTable in _pivotTables)
            {
                usedNumberFormats.UnionWith(pivotTable.NumberFormats.OfType<XLNumberFormat>());
                usedDxfs.UnionWith(pivotTable.Dxfs.OfType<XLDxfValue>());
            }
        }

        /// <summary>
        /// Write the ids of the saved formats. An id without a format is gone. A number format id that is not for a user format stays,
        /// because Excel has such formats for some languages.
        /// </summary>
        internal void UpdateIds(WorkbookPart workbookPart, SaveContext context)
        {
            foreach (var pivotTable in _pivotTables)
            {
                if (!workbookPart.TryGetPartById(pivotTable.RelId, out var part) || part is not PivotTablePart { PivotTableDefinition: { } definition })
                    continue;

                // The save doesn't add or remove elements, so an element has the same position as at the load.
                foreach (var (element, numberFormat) in GetNumberFormatElements(definition).Zip(pivotTable.NumberFormats))
                {
                    var id = numberFormat is { } format
                        ? checked((uint?)context.GetNumberFormatId(format))
                        : GetNumberFormatId(element)?.Value is < XLWorkbookStyles.FirstUserDefinedNumberFormatIndex and var languageId ? languageId : null;
                    if (element is PivotField pivotField)
                        pivotField.NumberFormatId = id;
                    else
                        ((DataField)element).NumberFormatId = id;
                }

                foreach (var (format, dxf) in GetFormats(definition).Zip(pivotTable.Dxfs))
                    format.FormatId = dxf is not null ? context.GetDxfId(dxf) : null;
            }
        }

        private static IEnumerable<OpenXmlElement> GetNumberFormatElements(PivotTableDefinition definition)
        {
            return (definition.PivotFields?.Elements<PivotField>() ?? [])
                .Concat<OpenXmlElement>(definition.DataFields?.Elements<DataField>() ?? []);
        }

        private static UInt32Value? GetNumberFormatId(OpenXmlElement element)
        {
            return element is PivotField pivotField ? pivotField.NumberFormatId : ((DataField)element).NumberFormatId;
        }

        private static IEnumerable<Format> GetFormats(PivotTableDefinition definition) => definition.Formats?.Elements<Format>() ?? [];

        /// <param name="RelId">The relationship of the workbook part to the pivot table.</param>
        /// <param name="NumberFormats">The formats of the pivot fields and of the data fields after them. Null for no format.</param>
        /// <param name="Dxfs">The differential formats of the elements <c>format</c>. Null for no format.</param>
        private sealed record PivotTableFormats(string RelId, IReadOnlyList<XLNumberFormat?> NumberFormats, IReadOnlyList<XLDxfValue?> Dxfs);
    }
}
