using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace ClosedXML.Excel.IO;

/// <summary>
/// Updates the references in the chart parts of a loaded file. The other content of a part stays as it is.
/// </summary>
internal static class ChartPartWriter
{
    private static readonly XNamespace Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace Chart2012 = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private static readonly XNamespace ChartEx = "http://schemas.microsoft.com/office/drawing/2014/chartex";

    /// <summary>
    /// The elements that have a formula as text. The extension of Excel 2013 has the formulas of filtered series and of data labels.
    /// </summary>
    private static readonly HashSet<XName> FormulaElements = [Chart + "f", Chart2012 + "f", Chart2012 + "sqref", ChartEx + "f", ChartEx + "nf"];

    internal static bool HasCharts(WorkbookPart workbookPart) => GetChartParts(workbookPart).Any();

    /// <summary>
    /// Update the references after changes of the workbook.
    /// </summary>
    internal static void UpdateReferences(WorkbookPart workbookPart, XLChartReferences references, XLWorkbook.SaveContext context)
    {
        if (!references.HasChanges)
            return;

        // Write no part before all parts have their new references. The references keep their changes after an exception.
        var changedParts = new List<(OpenXmlPart Part, XDocument Document)>();
        var newFormulas = new Dictionary<string, string>();
        foreach (var part in GetChartParts(workbookPart).Distinct())
        {
            if (Read(part) is { } document && UpdateReferences(document, references, newFormulas))
                changedParts.Add((part, document));
        }

        foreach (var (part, document) in changedParts)
            Write(part, document);

        context.SourceActions.Add(references.Clear);
    }

    /// <summary>
    /// Get the parts from the drawings of all sheets, for example also of a chart sheet.
    /// </summary>
    private static IEnumerable<OpenXmlPart> GetChartParts(WorkbookPart workbookPart)
    {
        return workbookPart.Parts
            .SelectMany(static sheet => sheet.OpenXmlPart.GetPartsOfType<DrawingsPart>())
            .SelectMany(static drawing => drawing.Parts)
            .Select(static part => part.OpenXmlPart)
            .Where(static part => part is ChartPart or ExtendedChartPart);
    }

    private static bool UpdateReferences(XDocument document, XLChartReferences references, Dictionary<string, string> newFormulas)
    {
        var isChanged = false;
        foreach (var element in document.Descendants().Where(static element => FormulaElements.Contains(element.Name)))
        {
            var formula = element.Value;
            if (string.IsNullOrWhiteSpace(formula))
                continue;

            // The series of a chart often have the same categories.
            if (!newFormulas.TryGetValue(formula, out var newFormula))
            {
                newFormula = references.UpdateFormula(formula);
                newFormulas.Add(formula, newFormula);
            }

            if (newFormula == formula)
                continue;

            element.Value = newFormula;
            isChanged = true;
        }

        if (document.Root?.Element(Chart + "pivotSource") is { } pivotSource && pivotSource.Element(Chart + "name") is { } name)
        {
            var newName = references.UpdatePivotSource(name.Value);

            // Without its pivot table, the chart is a chart of cells.
            if (newName is null)
                pivotSource.Remove();
            else if (newName != name.Value)
                name.Value = newName;
            else
                return isChanged;

            isChanged = true;
        }

        return isChanged;
    }

    /// <returns>The content, or null if it is not valid XML. The save keeps such a part.</returns>
    private static XDocument? Read(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream);
        try
        {
            return XDocument.Load(reader, System.Xml.Linq.LoadOptions.PreserveWhitespace);
        }
        catch (XmlException)
        {
            return null;
        }
    }

    private static void Write(OpenXmlPart part, XDocument document)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        using var writer = XmlWriter.Create(stream, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            NewLineHandling = NewLineHandling.Entitize
        });
        document.Save(writer);
    }
}
