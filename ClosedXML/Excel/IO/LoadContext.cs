using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.IO;

namespace ClosedXML.Excel.IO;

internal class LoadContext
{
    /// <summary>
    /// Conditional formats for pivot tables, loaded from sheets. Key is sheet name, value is the
    /// conditional formats.
    /// </summary>
    private readonly Dictionary<string, List<XLConditionalFormat>> _pivotCfs = new(XLHelper.SheetComparer);

    /// <summary>
    /// The values of the <c>cm</c> attribute for a cell with a dynamic array formula.
    /// </summary>
    internal HashSet<uint> DynamicArrayMetaIndexes { get; init; } = new();

    /// <summary>
    /// Is <c>1899-12-30</c> the ISO 8601 date with the serial number 0? Otherwise, it is <c>1899-12-31</c>.
    /// </summary>
    internal bool HasFullDateRange { get; init; }

    /// <summary>
    /// Is the workbook from a package in the strict format?
    /// </summary>
    internal bool IsStrict { get; init; }

    internal void AddPivotTableCf(string sheetName, XLConditionalFormat conditionalFormat)
    {
        if (!_pivotCfs.TryGetValue(sheetName, out var list))
        {
            list = new List<XLConditionalFormat>();
            _pivotCfs[sheetName] = list;
        }

        list.Add(conditionalFormat);
    }

    internal XLConditionalFormat GetPivotCf(string sheetName, int priority)
    {
        if (!_pivotCfs.TryGetValue(sheetName, out var list))
            throw PivotCfNotFoundException(sheetName, priority);

        var pivotCf = list.SingleOrDefault(x => x.Priority == priority);
        if (pivotCf is null)
            throw PivotCfNotFoundException(sheetName, priority);

        return pivotCf;
    }

    private static Exception PivotCfNotFoundException(string sheetName, int priority)
    {
        return PartStructureException.ExpectedElementNotFound($"conditional formatting for pivot table in sheet {sheetName} with priority {priority}");
    }
}
