using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using ClosedXML.Excel.Drawings;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel.IO;

/// <summary>
/// Updates the references in the charts, shapes and controls of a loaded file. The other content of a part stays as it is.
/// </summary>
internal static class DrawingReferenceWriter
{
    private static readonly XNamespace Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace Chart2012 = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private static readonly XNamespace ChartEx = "http://schemas.microsoft.com/office/drawing/2014/chartex";

    /// <summary>
    /// The elements that have a formula as text. The extension of Excel 2013 has the formulas of filtered series and of data labels.
    /// </summary>
    private static readonly HashSet<XName> FormulaElements = [Chart + "f", Chart2012 + "f", Chart2012 + "sqref", ChartEx + "f", ChartEx + "nf"];

    /// <summary>
    /// The attributes that have a link to cells. The key is the local name of the element. The name of an attribute has no namespace. The
    /// attribute <c>link</c> of an OLE object refers to a different file, and the attribute <c>macro</c> has the name of a macro.
    /// </summary>
    private static readonly Dictionary<string, string[]> LinkAttributes = new()
    {
        // A shape on a sheet or in a chart.
        ["sp"] = ["textlink"],

        // A picture of cells.
        ["cameraTool"] = ["cellRange"],

        // A form control.
        ["formControlPr"] = ["fmlaGroup", "fmlaLink", "fmlaRange", "fmlaTxbx"],

        // An ActiveX control.
        ["controlPr"] = ["linkedCell", "listFillRange"]
    };

    /// <summary>
    /// Does the package have parts of charts or controls, or a drawing of a different kind of sheet? The load reads the drawings of the
    /// worksheets and the VML parts, so it finds the links of their shapes.
    /// </summary>
    internal static bool HasParts(WorkbookPart workbookPart)
    {
        return workbookPart.Parts.Any(static sheet => sheet.OpenXmlPart.Parts.Any(part => part.OpenXmlPart switch
        {
            DrawingsPart drawingsPart => sheet.OpenXmlPart is not WorksheetPart || drawingsPart.Parts.Any(static drawing => drawing.OpenXmlPart is ChartPart or ExtendedChartPart),
            ControlPropertiesPart or EmbeddedControlPersistencePart => true,
            _ => false
        }));
    }

    /// <summary>
    /// Does the element of a drawing have a link to cells?
    /// </summary>
    internal static bool HasLink(OpenXmlElement element)
    {
        return element.Descendants().Any(static descendant => GetLinks(descendant).Any());
    }

    /// <summary>
    /// Update the links of the controls in the part of a sheet.
    /// </summary>
    /// <param name="worksheet">The new content of the part.</param>
    /// <param name="worksheetPart">The part.</param>
    /// <param name="sheet">The sheet.</param>
    /// <param name="context">The context of the save.</param>
    internal static void UpdateControls(Worksheet worksheet, WorksheetPart worksheetPart, XLWorksheet sheet, XLWorkbook.SaveContext context)
    {
        // Two sheets can have the same part. The first of them already updated the links.
        var references = sheet.Workbook.DrawingReferences;
        if (!references.HasChanges || !context.PartsWithNewControlLinks.Add(worksheetPart))
            return;

        // The controls are in an alternate content for the programs that don't know the parts of the form controls.
        var updater = references.CreateUpdater(sheet.Name, worksheetPart.Uri);
        foreach (var element in worksheet.ChildElements.Where(static element => element is AlternateContent or Controls))
            UpdateLinks(element, updater);
    }

    /// <summary>
    /// Update the links in the element and its descendants.
    /// </summary>
    /// <returns>Is a link different?</returns>
    internal static bool UpdateLinks(OpenXmlElement root, XLDrawingReferences.FormulaUpdater updater)
    {
        var isChanged = false;
        foreach (var element in root.Descendants())
        {
            foreach (var link in GetLinks(element).ToList())
            {
                var newLink = updater.Update(link.Value!);
                if (newLink == link.Value)
                    continue;

                element.SetAttribute(new OpenXmlAttribute(link.LocalName, string.Empty, newLink));
                isChanged = true;
            }
        }

        return isChanged;
    }

    private static IEnumerable<OpenXmlAttribute> GetLinks(OpenXmlElement element)
    {
        return LinkAttributes.TryGetValue(element.LocalName, out var names)
            ? element.GetAttributes().Where(attribute => attribute.NamespaceUri.Length == 0 && names.Contains(attribute.LocalName) && !string.IsNullOrWhiteSpace(attribute.Value))
            : [];
    }

    /// <summary>
    /// Update the references after changes of the workbook. The parts of the sheets must have their references from
    /// <see cref="UpdateControls"/>.
    /// </summary>
    /// <remarks>
    /// A file can use a part more than one time, for example a drawing in two sheets. The method updates each part one time. If two sheets
    /// have the part, a link without a sheet refers to the first of them in the order of the workbook.
    /// </remarks>
    internal static void UpdateReferences(WorkbookPart workbookPart, XLWorkbook workbook, XLWorkbook.SaveContext context)
    {
        var references = workbook.DrawingReferences;
        if (!references.HasChanges)
            return;

        // Write no part before all parts have their new references. The references keep their changes after an exception.
        var writeActions = new List<Action>();
        var chartUpdater = references.CreateUpdater(string.Empty);
        var updatedParts = new HashSet<OpenXmlPart>();
        foreach (var sheet in workbookPart.Workbook?.Sheets?.Elements<Sheet>() ?? [])
        {
            // The workbook part can also have relationships to parts of sheets that are not in the list of sheets.
            if (sheet.Id?.Value is not { } relId || !workbookPart.TryGetPartById(relId, out var sheetPart))
                continue;

            // A chart sheet, for example, can also have shapes.
            var sheetName = sheet.Name?.Value ?? string.Empty;
            var updater = references.CreateUpdater(sheetName);

            // ClosedXML has no model of a dialog sheet, so the part can have controls with an old link.
            if (sheetPart is DialogsheetPart)
                Update(sheetPart, document => UpdateLinks(document, updater));

            foreach (var part in sheetPart.Parts.Select(static part => part.OpenXmlPart))
            {
                switch (part)
                {
                    case ControlPropertiesPart:
                        Update(part, document => UpdateLinks(document, updater));
                        break;
                    case VmlDrawingPart:
                        UpdateVml(part, updater);
                        break;
                    case DrawingsPart:
                        var pictureUpdaters = context.PictureLinkChangeCounts.GetValueOrDefault(part)?
                            .ToDictionary(static picture => picture.Key, picture => references.CreateUpdater(sheetName, picture.Value));
                        Update(part, document => UpdateLinks(document, updater, pictureUpdaters));
                        foreach (var chartPart in part.Parts.Select(static drawing => drawing.OpenXmlPart).Where(static drawing => drawing is ChartPart or ExtendedChartPart))
                        {
                            Update(chartPart, document => UpdateChart(document, references, chartUpdater));
                            foreach (var shapesPart in chartPart.GetPartsOfType<ChartDrawingPart>())
                                Update(shapesPart, document => UpdateLinks(document, updater));
                        }

                        break;
                }
            }
        }

        writeActions.ForEach(static write => write());
        context.SourceActions.Add(() =>
        {
            UpdatePictureTemplates(workbook);
            references.Clear();
        });

        void Update(OpenXmlPart part, Func<XDocument, bool> update)
        {
            if (!updatedParts.Add(part))
                return;

            // The save of the pictures can load the content of the part. At its end, the save writes this content to the part.
            if (part.IsRootElementLoaded)
            {
                part.RootElement!.Save();
                part.UnloadRootElement();
            }

            if (Read(part) is { } document && update(document))
                writeActions.Add(() => Write(part, document));
        }

        void UpdateVml(OpenXmlPart part, XLDrawingReferences.FormulaUpdater updater)
        {
            if (!updatedParts.Add(part))
                return;

            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            var text = VmlDrawingText.Read(stream);
            var newText = VmlDrawingText.UpdateFormulas(text, updater.Update);
            if (newText == text)
                return;

            writeActions.Add(() =>
            {
                using var newStream = part.GetStream(FileMode.Create, FileAccess.Write);
                VmlDrawingText.Write(newStream, newText);
            });
        }
    }

    /// <summary>
    /// Update the links that the pictures keep for their copies. The next save applies only the later changes to a new copy.
    /// </summary>
    private static void UpdatePictureTemplates(XLWorkbook workbook)
    {
        foreach (var sheet in workbook.WorksheetsInternal)
        {
            foreach (var picture in sheet.Pictures.Cast<XLPicture>())
            {
                if (picture.Template is { HasLink: true } template)
                    picture.Template = template.WithNewLinks(workbook.DrawingReferences.CreateUpdater(sheet.Name, picture.LinkChangeCount));

                picture.LinkChangeCount = 0;
            }
        }
    }

    /// <param name="document">The content of the part.</param>
    /// <param name="updater">The updater for the links.</param>
    /// <param name="pictureUpdaters">The updaters for the pictures that already have some of the changes. The key is the id of the shape.</param>
    private static bool UpdateLinks(XDocument document, XLDrawingReferences.FormulaUpdater updater, IReadOnlyDictionary<uint, XLDrawingReferences.FormulaUpdater>? pictureUpdaters = null)
    {
        var isChanged = false;
        foreach (var element in document.Descendants())
        {
            if (!LinkAttributes.TryGetValue(element.Name.LocalName, out var names))
                continue;

            foreach (var attribute in names.Select(name => element.Attribute(name)).OfType<XAttribute>())
            {
                var newLink = GetUpdater(element).Update(attribute.Value);
                if (newLink == attribute.Value)
                    continue;

                attribute.Value = newLink;
                isChanged = true;
            }
        }

        return isChanged;

        XLDrawingReferences.FormulaUpdater GetUpdater(XElement element)
        {
            if (pictureUpdaters is null)
                return updater;

            var picture = element.Ancestors().FirstOrDefault(static ancestor => ancestor.Name.LocalName == "pic");
            var properties = picture?.Descendants().FirstOrDefault(static descendant => descendant.Name.LocalName == "cNvPr");
            return uint.TryParse(properties?.Attribute("id")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id)
                ? pictureUpdaters.GetValueOrDefault(id, updater)
                : updater;
        }
    }

    private static bool UpdateChart(XDocument document, XLDrawingReferences references, XLDrawingReferences.FormulaUpdater updater)
    {
        var isChanged = false;
        foreach (var element in document.Descendants().Where(static element => FormulaElements.Contains(element.Name)))
        {
            // A formula of a chart has a sheet for each reference.
            var newFormula = updater.Update(element.Value);
            if (newFormula == element.Value)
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
