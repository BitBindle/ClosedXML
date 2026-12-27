using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// The areas and the formulas of the conditional formats in the extension list of a sheet. Excel puts a rule there if it refers to a
/// different sheet or if Excel 2007 does not know it. The file keeps the other properties of the rule, so the public API does not
/// have it. The areas and the formulas follow the changes of the workbook in the same way as the other conditional formats.
/// </summary>
internal sealed class XLExtensionRules : XLConditionalFormats
{
    internal XLExtensionRules(XLWorksheet worksheet)
        : base(worksheet)
    {
    }

    /// <summary>
    /// The ids of the rules in the file. If the collection has no rule with such an id, the save removes the rule.
    /// </summary>
    internal HashSet<string> LoadedIds { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The rules of the pivot tables. A change of the workbook changes their formulas, but a shift, a copy or a clear of cells
    /// does not change their areas.
    /// </summary>
    internal List<XLConditionalFormat> PivotTableFormats { get; } = [];

    /// <summary>
    /// Add a copy of a rule. If this collection has a rule that can be one rule with the copy, the rule also gets the areas of the
    /// copy.
    /// </summary>
    internal void AddCopy(XLConditionalFormat copy)
    {
        if (CanJoin(copy))
        {
            foreach (var rule in this.Where<XLConditionalFormat>(rule => rule.ExtensionElement == copy.ExtensionElement))
            {
                if (XLConditionalFormat.NoRangeComparer.Equals(rule, copy))
                {
                    rule.SetAreas(rule.GetConsolidatedAreas(new XLAreaList([.. rule.Areas, .. copy.Areas])));
                    return;
                }
            }
        }

        Add(copy);
    }

    /// <summary>
    /// Copy the rules of a cell. A rule of this sheet gets the new cell. A copy of a rule of a different sheet joins the other copies.
    /// </summary>
    internal void CopyCellFrom(XLExtensionRules source, Point sourcePoint, Point targetPoint)
    {
        if (source == this)
        {
            CopyFrom(source, sourcePoint, targetPoint, true);
            return;
        }

        foreach (var copy in CreateCopies(source, sourcePoint, targetPoint))
            AddCopy(copy);
    }

    private protected override IEnumerable<XLConditionalFormat> GetPivotTableFormats() => PivotTableFormats;
}
