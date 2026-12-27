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
    /// The largest priority number of all rules in the extension list of the file. The list can have a rule that is not in this collection,
    /// for example a rule without an id.
    /// </summary>
    internal int LargestPriorityInFile { get; set; }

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
        if (conditionalFormats.Count == 0 && extensionRules.Count == 0)
            return;

        if (extensionRules.Count == 0 && LargestPriorityInFile == 0 && !GetOtherRules().Any())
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
            .Append(LargestPriorityInFile)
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
                    rule.SetAreas(GetJoinedAreas(rule, copy.Areas));
                    return;
                }
            }
        }

        // The copy has a different priority, so it is a new rule also in the sheet of the original rule.
        copy.ExtensionRuleId = null;
        Add(copy);
    }

    /// <summary>
    /// Add areas to the areas of a rule, and join adjacent areas.
    /// </summary>
    private static XLAreaList GetJoinedAreas(XLConditionalFormat rule, XLAreaList newAreas)
    {
        // A consolidation of all areas for each copy needs much time. Only the areas beside the new areas can change.
        var neighborhood = new XLAreaList(newAreas.Select(area => area.WithNeighbors()).ToList());
        var areasByPosition = rule.Areas.ToLookup(neighborhood.IntersectsWith);
        var joinedAreas = new XLAreaList([.. areasByPosition[true], .. newAreas]).GetConsolidated();
        var areas = new XLAreaList([.. areasByPosition[false], .. joinedAreas]).WithFirstPoint(rule.Areas[0].FirstPoint);
        return rule.CanMoveFormulas(areas[0].FirstPoint) ? areas : new XLAreaList(rule.Areas.Concat(newAreas).Distinct().ToList());
    }

    /// <summary>
    /// Get the rule with the largest priority number that has a cell in the areas.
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
