using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel.IO;

/// <summary>
/// Repairs the <c>sheet</c> elements of a workbook part, so that ClosedXML can load a file that Excel can only open with a
/// repair. The result has the same sheets as the repair of Excel. The load and the save must see the same elements, so both call
/// the method, and the repair of a repaired part changes nothing.
/// </summary>
internal static class SheetElementRepair
{
    /// <summary>
    /// The largest id of a sheet in a file.
    /// </summary>
    private const uint MaxSheetId = 65534;

    /// <summary>
    /// Remove the relationship ids that have no relationship, and give a new id to each sheet that has the id of an earlier sheet.
    /// </summary>
    internal static void Repair(WorkbookPart workbookPart)
    {
        if (workbookPart.Workbook?.Sheets is not { } sheets)
            return;

        var elements = sheets.Elements<Sheet>().ToList();
        foreach (var element in elements)
        {
            // A sheet without a relationship id is an empty sheet.
            if (element.Id?.Value is { Length: > 0 } relId && !HasRelationship(workbookPart, relId))
                element.Id = string.Empty;
        }

        // An element without an id stays as it is. The load throws an exception for it.
        var ids = elements.Select(static element => element.SheetId?.Value).OfType<uint>().ToHashSet();
        var earlierIds = new HashSet<uint>();
        var lastId = ids.Count > 0 ? ids.Max() : 0;
        foreach (var element in elements)
        {
            if (element.SheetId?.Value is not { } id || earlierIds.Add(id))
                continue;

            // If no larger id is free, use the smallest free one.
            if (lastId >= MaxSheetId)
                lastId = 0;

            do
            {
                lastId++;
            } while (!ids.Add(lastId));

            element.SheetId = lastId;
        }
    }

    /// <remarks>
    /// The behavior of Excel for a sheet in a different file is not known. The load throws an exception for it.
    /// </remarks>
    private static bool HasRelationship(WorkbookPart workbookPart, string relId)
    {
        return workbookPart.TryGetPartById(relId, out _) || workbookPart.ExternalRelationships.Any(relationship => relationship.Id == relId);
    }
}
