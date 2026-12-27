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
    /// The highest priority of all rules in the extension list of the file. The list can have a rule that is not in this collection,
    /// for example a rule without an id.
    /// </summary>
    internal int HighestPriorityInFile { get; set; }

    /// <summary>
    /// The rules of the pivot tables. A change of the workbook changes their formulas. Their areas move only with their pivot
    /// table, and a copy or a clear of cells does not change them.
    /// </summary>
    internal List<XLConditionalFormat> PivotTableFormats { get; } = [];

    /// <summary>
    /// Add the copies of the rules of an area to the sheet. The copies are after the rules of the sheet, and they keep their order.
    /// </summary>
    /// <remarks>
    /// The areas of a rule without an id are not known. If a copy joins a rule of the sheet, it can be before a rule without an id.
    /// </remarks>
    /// <param name="conditionalFormats">The copies of the other conditional formats.</param>
    /// <param name="extensionRules">The copies of the rules in the extension list.</param>
    internal void AddCopies(List<XLConditionalFormat> conditionalFormats, List<XLConditionalFormat> extensionRules)
    {
        if (extensionRules.Count == 0 && HighestPriorityInFile == 0 && !GetOtherRules().Any())
        {
            // Without extension rules, the position in the collection is sufficient for the order. The save sets the priorities.
            foreach (var copy in conditionalFormats)
            {
                copy.Priority = 0;
                _worksheet.ConditionalFormats.Add(copy);
            }

            return;
        }

        // At an equal priority, an extension rule is after the other conditional formats.
        var priority = GetOtherRules()
            .Select(rule => rule.Priority)
            .Append(HighestPriorityInFile)
            .Append(_worksheet.ConditionalFormats.RaisePriorities())
            .Max();
        foreach (var copy in conditionalFormats.Concat(extensionRules).OrderBy(copy => copy.Priority))
        {
            copy.Priority = ++priority;
            if (copy.ExtensionElement is null)
                _worksheet.ConditionalFormats.Add(copy);
            else
                AddCopy(copy);
        }
    }

    /// <summary>
    /// Add a copy of a rule. If this collection has a rule that can be one rule with the copy, the rule also gets the areas of the
    /// copy.
    /// </summary>
    private void AddCopy(XLConditionalFormat copy)
    {
        if (CanJoin(copy))
        {
            // If a different rule for the cells is after a rule, a join changes the order of the two rules.
            var lastRule = GetLastRule(copy.Areas, except: null);
            foreach (var rule in this.Where<XLConditionalFormat>(rule => rule.ExtensionElement == copy.ExtensionElement))
            {
                var otherRule = rule == lastRule ? GetLastRule(copy.Areas, except: rule) : lastRule;
                if (!(otherRule?.Priority >= rule.Priority) && XLConditionalFormat.NoRangeComparer.Equals(rule, copy))
                {
                    var areas = new XLAreaList([.. rule.Areas, .. copy.Areas]);

                    // The consolidation reads all areas, so many copies need much time. Areas with a distance stay separate.
                    var hasDistance = !copy.Areas.Any(area => rule.Areas.IntersectsWith(area.WithNeighbors()));
                    rule.SetAreas(hasDistance ? areas : rule.GetConsolidatedAreas(areas));
                    return;
                }
            }
        }

        // The copy has a different priority, so it is a new rule also in the sheet of the original rule.
        copy.ExtensionRuleId = null;
        Add(copy);
    }

    /// <summary>
    /// Get the rule with the highest priority number that has a cell in the areas.
    /// </summary>
    private XLConditionalFormat? GetLastRule(XLAreaList areas, XLConditionalFormat? except)
    {
        return _worksheet.ConditionalFormats.Concat<XLConditionalFormat>(GetOtherRules())
            .Where(rule => rule != except && areas.Any(rule.Areas.IntersectsWith))
            .MaxBy(rule => rule.Priority);
    }

    /// <summary>
    /// Get all rules of the sheet and its pivot tables except the <see cref="XLWorksheet.ConditionalFormats"/>.
    /// </summary>
    private IEnumerable<XLConditionalFormat> GetOtherRules()
    {
        return this.Concat<XLConditionalFormat>(PivotTableFormats).Concat(base.GetPivotTableFormats());
    }

    private protected override IEnumerable<XLConditionalFormat> GetPivotTableFormats() => PivotTableFormats;
}
