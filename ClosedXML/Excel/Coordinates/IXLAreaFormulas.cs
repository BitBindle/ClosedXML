using System.Collections.Generic;
using System.Linq;
using ClosedXML.Parser;

namespace ClosedXML.Excel;

/// <summary>
/// A rule for a list of areas, for example a data validation. The relative references of its formulas belong to
/// the first cell of the first area.
/// </summary>
internal interface IXLAreaFormulas
{
    /// <summary>
    /// The areas of the rule. The setter does not change the formulas.
    /// </summary>
    XLAreaList Areas { get; set; }

    /// <summary>
    /// Change the relative references of the formulas for a new first cell.
    /// </summary>
    /// <param name="origin">The old first cell.</param>
    /// <param name="destination">The new first cell.</param>
    void MoveFormulas(Point origin, Point destination);

    /// <summary>
    /// Change the references of the formulas.
    /// </summary>
    /// <param name="sheetName">The name of the sheet of the rule.</param>
    /// <param name="origin">The first cell of the rule.</param>
    /// <param name="refMod">The change of the references.</param>
    void ModifyFormulas(string sheetName, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod);

    /// <summary>
    /// Get the formulas relative to the first cell. Two copies of a rule do the same check when these texts are equal.
    /// </summary>
    IReadOnlyList<string> GetRelativeFormulas();

    /// <summary>
    /// Create a copy of the rule for other cells. The copy does not belong to a sheet yet.
    /// </summary>
    /// <param name="areas">The cells of the copy. It must have an area.</param>
    IXLAreaFormulas CreateCopy(XLAreaList areas);
}

internal static class XLAreaFormulasExtensions
{
    /// <summary>
    /// Set the areas of a rule. Each cell that stays in the rule keeps the meaning of the formulas.
    /// </summary>
    internal static void SetAreas(this IXLAreaFormulas rule, XLAreaList areas)
    {
        if (rule.Areas.Count > 0 && areas.Count > 0)
        {
            var origin = rule.Areas[0].FirstPoint;
            areas = areas.WithFirstPoint(origin);
            rule.MoveFormulas(origin, areas[0].FirstPoint);
        }

        rule.Areas = areas;
    }

    /// <summary>
    /// Join adjacent areas. The first cell of the rule stays the first one if an area starts there. A move of the
    /// formulas can put a reference at the other side of the sheet. Then only equal areas join, so the user finds the formula again.
    /// </summary>
    /// <param name="rule">The rule with the formulas. It must have an area.</param>
    /// <param name="areas">The areas to join. The first area of the rule is the first one. An area can be in the list more than once.</param>
    internal static XLAreaList GetConsolidatedAreas(this IXLAreaFormulas rule, XLAreaList areas)
    {
        var consolidatedAreas = areas.GetConsolidated().WithFirstPoint(rule.Areas[0].FirstPoint);
        return rule.CanMoveFormulas(consolidatedAreas[0].FirstPoint) ? consolidatedAreas : new XLAreaList(areas.Distinct().ToList());
    }

    /// <summary>
    /// Can the formulas move from the first cell of the rule to the destination, so all references stay on their side of the
    /// sheet? A reference that goes over the edge of the sheet continues at the other side.
    /// </summary>
    internal static bool CanMoveFormulas(this IXLAreaFormulas rule, Point destination)
    {
        if (rule.Areas[0].FirstPoint == destination)
            return true;

        var copy = rule.CreateCopy(new XLAreaList(new Area(destination)));
        return copy.GetRelativeFormulas().SequenceEqual(rule.GetRelativeFormulas());
    }
}
