using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.ContentManagers;
using ClosedXML.Extensions;
using ClosedXML.IO;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeExcel = DocumentFormat.OpenXml.Office.Excel;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Excel.IO;

/// <summary>
/// The load and the save of <see cref="XLExtensionRules"/>.
/// </summary>
internal static class ExtensionRules
{
    /// <summary>
    /// Load the areas and the formulas of the rules. The method ignores the extensions of other rules, for example of the data bars.
    /// </summary>
    internal static void Load(WorksheetExtensionList extensions, XLWorksheet worksheet)
    {
        var otherIds = worksheet.ConditionalFormats.Select<XLConditionalFormat, string>(cf => cf.Id.WrapInBraces()).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var rules in extensions.Descendants<X14.ConditionalFormattingRule>().ToLookup(rule => rule.Id?.Value, StringComparer.OrdinalIgnoreCase))
        {
            // The save needs the id to find the rule.
            if (rules.Key is not { } id || otherIds.Contains(id) || rules.Count() > 1)
                continue;

            var rule = rules.Single();
            var isOfPivotTable = rule.Parent is X14.ConditionalFormatting { Pivot.Value: true };
            var isExtensionOfOtherRule = rule.Type?.Value == ConditionalFormatValues.DataBar && rule.Priority is null;
            if (isExtensionOfOtherRule || GetAreas(rule) is not { Count: > 0 } areas)
                continue;

            var extensionRule = new XLConditionalFormat(worksheet, areas)
            {
                ExtensionRuleId = id,

                // Only the copy of a rule needs the element. The rules of a pivot table have no copies.
                ExtensionElement = isOfPivotTable ? null : (X14.ConditionalFormattingRule)rule.CloneNode(true),
                Priority = rule.Priority?.Value ?? 0,
            };
            if (rule.Type is not null)
                extensionRule.ConditionalFormatType = rule.Type.Value.ToClosedXml();

            // The text of a formula is an ST_Xstring.
            foreach (var formula in GetFormulas(rule))
                extensionRule.Values.Add(new XLFormula { _value = XStringConvert.Decode(formula.Text), IsFormula = true });

            if (isOfPivotTable)
                worksheet.ExtensionRules.PivotTableFormats.Add(extensionRule);
            else
                worksheet.ExtensionRules.Add(extensionRule);

            worksheet.ExtensionRules.LoadedIds.Add(id);
        }
    }

    /// <summary>
    /// Write the areas and the formulas to the rules of the file.
    /// </summary>
    /// <param name="element">The element with the extension list.</param>
    /// <param name="worksheet">The sheet with the rules.</param>
    /// <param name="cm">The contents of the sheet element.</param>
    /// <param name="context">The method adds the changes to it that are necessary for the next save.</param>
    internal static void Save(Worksheet element, XLWorksheet worksheet, XLWorksheetContentManager cm, XLWorkbook.SaveContext context)
    {
        var extensionRules = worksheet.ExtensionRules;
        if (extensionRules.LoadedIds.Count > 0)
            SaveLoadedRules(element, worksheet, context);

        // A copy of a rule of a different sheet has no element in this file.
        var newRules = extensionRules.Where<XLConditionalFormat>(rule => rule.ExtensionRuleId is null).ToList();
        if (newRules.Count > 0)
            AddNewRules(WorksheetPartWriter.GetOrAddConditionalFormattings(element, cm), newRules, worksheet, context);
    }

    private static void AddNewRules(X14.ConditionalFormattings parent, List<XLConditionalFormat> newRules, XLWorksheet worksheet, XLWorkbook.SaveContext context)
    {
        // A copied range has new rules without a priority. They are after the other rules of the sheet. The rules of a copied
        // sheet have a priority.
        var lastPriority = parent.Descendants<X14.ConditionalFormattingRule>()
            .Select(rule => rule.Priority?.Value ?? 0)
            .Concat(worksheet.ConditionalFormats.Concat<XLConditionalFormat>(newRules).Select(rule => rule.Priority))
            .Append(1)
            .Max();
        foreach (var rule in newRules)
        {
            var id = rule.Id.WrapInBraces();
            var ruleElement = (X14.ConditionalFormattingRule)rule.ExtensionElement!.CloneNode(true);
            ruleElement.Id = id;
            if (ruleElement.Priority is not null)
                ruleElement.Priority = rule.Priority > 0 ? rule.Priority : lastPriority;

            var ruleParent = new X14.ConditionalFormatting(ruleElement, new OfficeExcel.ReferenceSequence());
            ruleParent.AddNamespaceDeclaration("xm", OpenXmlConst.XmMain2006);
            parent.Append(ruleParent);
            SetAreasAndFormulas(ruleElement, rule, worksheet);
            SetIdAfterSave(rule, id, worksheet, context);
        }
    }

    /// <summary>
    /// After the save, the file of the sheet has a rule with the id.
    /// </summary>
    private static void SetIdAfterSave(XLConditionalFormat rule, string id, XLWorksheet worksheet, XLWorkbook.SaveContext context)
    {
        context.SourceActions.Add(() =>
        {
            rule.ExtensionRuleId = id;
            worksheet.ExtensionRules.LoadedIds.Add(id);
        });
    }

    private static void SaveLoadedRules(Worksheet element, XLWorksheet worksheet, XLWorkbook.SaveContext context)
    {
        var extensionRules = worksheet.ExtensionRules;

        var rulesById = extensionRules.Concat<XLConditionalFormat>(extensionRules.PivotTableFormats).ToLookup(rule => rule.ExtensionRuleId, StringComparer.OrdinalIgnoreCase);
        var elements = element.Elements<WorksheetExtensionList>()
            .SelectMany(list => list.Descendants<X14.ConditionalFormattingRule>())
            .Where(rule => rule.Id?.Value is { } id && extensionRules.LoadedIds.Contains(id))
            .ToList();
        foreach (var ruleElement in elements)
        {
            var rules = rulesById[ruleElement.Id!.Value].ToList();

            // A shift can split a rule. Each new rule gets a copy of the element with its own id.
            for (var i = rules.Count - 1; i > 0; --i)
                AddCopy(ruleElement, rules[i]);

            if (rules.Count > 0)
                SetAreasAndFormulas(ruleElement, rules[0], worksheet);
            else
                Remove(ruleElement);
        }

        void AddCopy(X14.ConditionalFormattingRule ruleElement, XLConditionalFormat rule)
        {
            var parent = (X14.ConditionalFormatting)ruleElement.Parent!;
            var copy = (X14.ConditionalFormattingRule)ruleElement.CloneNode(true);
            var id = rule.Id.WrapInBraces();
            copy.Id = id;
            var newParent = (X14.ConditionalFormatting)parent.CloneNode(false);
            newParent.Append(copy, new OfficeExcel.ReferenceSequence { Text = string.Empty });
            parent.InsertAfterSelf(newParent);
            SetAreasAndFormulas(copy, rule, worksheet);
            SetIdAfterSave(rule, id, worksheet, context);
        }
    }

    private static void SetAreasAndFormulas(X14.ConditionalFormattingRule ruleElement, XLConditionalFormat rule, XLWorksheet worksheet)
    {
        foreach (var (formula, value) in GetFormulas(ruleElement).Zip(rule.Values.OrderBy(value => value.Key).Select(value => value.Value!.Value)))
        {
            if (XStringConvert.Decode(formula.Text) != value)
                formula.Text = XmlEncoder.EncodeString(value);
        }

        if (GetAreas(ruleElement) is { } oldAreas && oldAreas.SequenceEqual(rule.Areas))
            return;

        // Other rules can have the same parent element, but the areas of all rules do not always change in the same way.
        var parent = (X14.ConditionalFormatting)ruleElement.Parent!;
        if (parent.Elements<X14.ConditionalFormattingRule>().Skip(1).Any())
        {
            var newParent = (X14.ConditionalFormatting)parent.CloneNode(false);
            ruleElement.Remove();
            newParent.Append(ruleElement, new OfficeExcel.ReferenceSequence());
            parent.InsertAfterSelf(newParent);
            parent = newParent;
        }

        parent.GetFirstChild<OfficeExcel.ReferenceSequence>()!.Text = WorksheetPartWriter.GetSequenceOfReferences(worksheet, rule.Areas, relative: true);
    }

    /// <summary>
    /// Remove a rule of the extension list. Other rules can have the same areas, so the parent element can also
    /// contain them. Remove the parent element only if it has no other rule.
    /// </summary>
    internal static void Remove(X14.ConditionalFormattingRule rule)
    {
        var parent = rule.Parent;
        rule.Remove();
        if (parent?.Elements<X14.ConditionalFormattingRule>().Any() is false)
            parent.Remove();
    }

    /// <summary>
    /// Get the areas of a rule, or null if the text of the areas is not valid.
    /// </summary>
    internal static XLAreaList? GetAreas(X14.ConditionalFormattingRule rule)
    {
        var areas = new List<Area>();
        var references = rule.Parent?.GetFirstChild<OfficeExcel.ReferenceSequence>()?.Text ?? string.Empty;
        foreach (var reference in references.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
        {
            if (!Area.TryParse(reference, out var area))
                return null;

            areas.Add(area);
        }

        return new XLAreaList(areas);
    }

    /// <summary>
    /// Get the formulas of a rule, also the ones of the thresholds of a color scale, a data bar or an icon set.
    /// </summary>
    private static IEnumerable<OfficeExcel.Formula> GetFormulas(OpenXmlElement rule) => rule.Descendants<OfficeExcel.Formula>();
}
