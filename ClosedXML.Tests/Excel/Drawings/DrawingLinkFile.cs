using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Tests.Excel.Drawings;

/// <summary>
/// A file with shapes and controls that have links to cells. ClosedXML can't create these shapes and controls.
/// </summary>
internal static class DrawingLinkFile
{
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string SheetDrawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private const string ChartDrawing = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
    private const string Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string Drawing2010 = "http://schemas.microsoft.com/office/drawing/2010/main";
    private const string Spreadsheet2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string OleLink = "[1]!''''";

    /// <summary>
    /// The place of a link to a cell from a shape in a chart on the chart sheet.
    /// </summary>
    internal const string ChartSheetPlace = "chart sheet: chart/sp@textlink";

    /// <summary>
    /// The places of the links. All other places are on the sheet <c>Form</c>.
    /// </summary>
    internal static readonly string[] Places =
    [
        "sp@textlink", "grpSp/sp@textlink", "cameraTool@cellRange", "chart/sp@textlink", ChartSheetPlace,
        "fmlaLink", "fmlaRange", "fmlaGroup", "fmlaTxbx", "controlPr@linkedCell", "controlPr@listFillRange",
        "FmlaLink", "FmlaRange", "FmlaGroup", "FmlaTxbx", "FmlaPict"
    ];

    /// <summary>
    /// Create a file with the sheets <c>Data</c>, <c>Form</c>, <c>Other</c> and a chart sheet.
    /// </summary>
    /// <param name="links">The links. Each place has a shape or a control for each link.</param>
    /// <param name="change">A change of the workbook before the test adds the shapes.</param>
    /// <param name="changeVml">A change of the VML part.</param>
    /// <param name="vmlEncoding">The encoding of the VML part. The default is UTF-8.</param>
    internal static MemoryStream Create(string[] links, Action<XLWorkbook> change = null, Func<string, string> changeVml = null, Encoding vmlEncoding = null)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Data").Cell("A1").InsertData(new[] { "Name", "a", "b", "c" });
        wb.AddWorksheet("Form").Cell("A1").Value = 1;
        wb.AddWorksheet("Other");
        change?.Invoke(wb);
        var stream = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var workbookPart = document.WorkbookPart!;
            var sheets = workbookPart.Workbook!.Sheets!;
            var formPart = GetSheetPart(workbookPart, "Form");
            var worksheet = formPart.Worksheet!;
            var id = 1000;
            links = links.Select(link => new XText(link).ToString().Replace("'", "&apos;")).ToArray();
            var shapes = links.Select(link =>
                CreateAnchor(CreateShape(link)) +
                CreateAnchor($"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id='{id++}' name='Group'/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>{CreateShape(link)}</xdr:grpSp>") +
                // Excel writes the picture of the camera in this form.
                $"<mc:AlternateContent xmlns:mc='{Compatibility}'><mc:Choice xmlns:a14='{Drawing2010}' Requires='a14'>{CreateAnchor(CreateCamera(link))}</mc:Choice><mc:Fallback/></mc:AlternateContent>");
            AddDrawing(formPart, frame => string.Concat(shapes) + CreateAnchor(frame));
            worksheet.RemoveAllChildren<Drawing>();
            worksheet.AddChild(new Drawing { Id = formPart.GetIdOfPart(formPart.DrawingsPart!) });

            var vml = $"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">{string.Concat(links.Select(CreateVmlShape))}</xml>";
            var vmlPart = formPart.VmlDrawingParts.SingleOrDefault();
            if (vmlPart is null)
            {
                vmlPart = formPart.AddNewPart<VmlDrawingPart>();
                worksheet.AddChild(new LegacyDrawing { Id = formPart.GetIdOfPart(vmlPart) });
            }
            else
            {
                // The part has the shapes of the comments.
                using var reader = new StreamReader(vmlPart.GetStream());
                vml = reader.ReadToEnd().Replace("</xml>", string.Concat(links.Select(CreateVmlShape)) + "</xml>")
                    .Replace("<xml>", "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">");
            }

            Write(vmlPart, changeVml?.Invoke(vml) ?? vml, vmlEncoding);

            var controls = string.Concat(links.Select((link, index) =>
            {
                var controlPart = formPart.AddNewPart<ControlPropertiesPart>();
                Write(controlPart, $"<formControlPr xmlns='{Spreadsheet2010}' objectType='Drop' fmlaGroup='{link}' fmlaLink='{link}' fmlaRange='{link}' fmlaTxbx='{link}'/>");
                return $"<mc:AlternateContent><mc:Choice Requires='x14'><control shapeId='{1025 + index}' r:id='{formPart.GetIdOfPart(controlPart)}' name='Control {index}'>" +
                       $"<controlPr defaultSize='0' macro='[0]!Data' linkedCell='{link}' listFillRange='{link}'><anchor><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></controlPr></control></mc:Choice></mc:AlternateContent>";
            }));
            worksheet.InsertAfter(
                new AlternateContent($"<mc:AlternateContent xmlns:mc='{Compatibility}' xmlns='{PackageEditor.Main}' xmlns:r='{Relationships}' xmlns:xdr='{SheetDrawing}' xmlns:x14='{Spreadsheet2010}'><mc:Choice Requires='x14'><controls>{controls}</controls></mc:Choice></mc:AlternateContent>"),
                worksheet.GetFirstChild<LegacyDrawing>());
            worksheet.InsertAfter(new OleObjects(new OleObject { ProgId = "Excel.Sheet.12", Link = OleLink, ShapeId = 1100 }), worksheet.GetFirstChild<LegacyDrawing>());

            var chartSheetPart = workbookPart.AddNewPart<ChartsheetPart>();
            AddDrawing(chartSheetPart, frame => $"<xdr:absoluteAnchor><xdr:pos x='0' y='0'/><xdr:ext cx='900' cy='900'/>{frame}<xdr:clientData/></xdr:absoluteAnchor>");
            chartSheetPart.Chartsheet = new Chartsheet(new ChartSheetViews(new ChartSheetView { WorkbookViewId = 0 }), new Drawing { Id = chartSheetPart.GetIdOfPart(chartSheetPart.DrawingsPart!) });
            sheets.Append(new Sheet { Name = "Chart", SheetId = 100, Id = workbookPart.GetIdOfPart(chartSheetPart) });

            string CreateShape(string link) =>
                $"<xdr:sp macro='[0]!Data' textlink='{link}'><xdr:nvSpPr><xdr:cNvPr id='{id++}' name='Shape'/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>";

            string CreateCamera(string link) =>
                $"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id='{id++}' name='Camera'/><xdr:cNvPicPr><a:extLst><a:ext uri='{{84589F7E-364E-4C9E-8A38-B11213B215E9}}'><a14:cameraTool cellRange='{link}' spid='_x0000_s1025'/></a:ext></a:extLst></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill/><xdr:spPr/></xdr:pic>";

            string CreateVmlShape(string link) =>
                $"<v:shape id=\"_x0000_s{id++ + 25}\" type=\"#_x0000_t201\"><x:ClientData ObjectType=\"Drop\"><x:FmlaMacro>[0]!Data</x:FmlaMacro>" +
                string.Concat(new[] { "FmlaRange", "FmlaLink", "FmlaPict", "FmlaGroup" }.Select(name => $"<x:{name}>{link}</x:{name}>")) + $"<x:FmlaTxbx>\r\n    {link}</x:FmlaTxbx></x:ClientData></v:shape>";

            void AddDrawing(OpenXmlPart sheetPart, Func<string, string> createContent)
            {
                // The file can have a part with a picture.
                var drawingsPart = sheetPart.GetPartsOfType<DrawingsPart>().SingleOrDefault() ?? sheetPart.AddNewPart<DrawingsPart>();
                var chartPart = drawingsPart.AddNewPart<ChartPart>();
                var chartDrawingPart = chartPart.AddNewPart<ChartDrawingPart>();
                Write(chartDrawingPart, $"<c:userShapes xmlns:c='{Chart}' xmlns:cdr='{ChartDrawing}' xmlns:a='{Drawing}'>" +
                                        string.Concat(links.Select(link => $"<cdr:relSizeAnchor><cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from><cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to><cdr:sp macro='' textlink='{link}'><cdr:nvSpPr><cdr:cNvPr id='{id++}' name='Shape'/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr/></cdr:sp></cdr:relSizeAnchor>")) +
                                        "</c:userShapes>");
                Write(chartPart, $"<c:chartSpace xmlns:c='{Chart}' xmlns:r='{Relationships}'><c:chart><c:plotArea><c:layout/><c:pieChart><c:varyColors val='1'/></c:pieChart></c:plotArea></c:chart><c:userShapes r:id='{chartPart.GetIdOfPart(chartDrawingPart)}'/></c:chartSpace>");
                var frame = $"<xdr:graphicFrame macro=''><xdr:nvGraphicFramePr><xdr:cNvPr id='{id++}' name='Chart 1'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x='0' y='0'/><a:ext cx='0' cy='0'/></xdr:xfrm><a:graphic><a:graphicData uri='{Chart}'><c:chart xmlns:c='{Chart}' r:id='{drawingsPart.GetIdOfPart(chartPart)}'/></a:graphicData></a:graphic></xdr:graphicFrame>";
                var content = $"<xdr:wsDr xmlns:xdr='{SheetDrawing}' xmlns:a='{Drawing}' xmlns:r='{Relationships}'>{createContent(frame)}</xdr:wsDr>";
                if (drawingsPart.Parts.Count() == 1)
                    Write(drawingsPart, content);
                else
                    Write(drawingsPart, ReadText(drawingsPart).Replace("</xdr:wsDr>", content[(content.IndexOf('>') + 1)..]));
            }
        }

        stream.Position = 0;
        return stream;

        static string CreateAnchor(string content) =>
            $"<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{content}<xdr:clientData/></xdr:twoCellAnchor>";
    }

    /// <summary>
    /// Create a file with the sheets <c>Data</c> and <c>Form</c>. The sheet <c>Form</c> has a picture of cells without an alternate
    /// content.
    /// </summary>
    /// <param name="link">The link of the picture.</param>
    /// <param name="isInTwoSheets">Does the sheet <c>Data</c> have the same drawing part as the sheet <c>Form</c>?</param>
    internal static MemoryStream CreateCameraPicture(string link, bool isInTwoSheets = false)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Data");
        using var image = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\ImageHandling.png"));
        wb.AddWorksheet("Form").AddPicture(image);
        var stream = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var drawingsPart = GetSheetPart(document.WorkbookPart!, "Form").DrawingsPart!;
            Write(drawingsPart, ReadText(drawingsPart).Replace("</xdr:cNvPicPr>", $"<a:extLst><a:ext uri='{{84589F7E-364E-4C9E-8A38-B11213B215E9}}'><a14:cameraTool xmlns:a14='{Drawing2010}' cellRange='{link}'/></a:ext></a:extLst></xdr:cNvPicPr>"));
            if (isInTwoSheets)
            {
                var dataPart = GetSheetPart(document.WorkbookPart!, "Data");
                dataPart.AddPart(drawingsPart, "rIdD");
                dataPart.Worksheet!.AddChild(new Drawing { Id = "rIdD" });
            }
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Create a file with the sheet <c>Data</c> and a sheet that is not a worksheet. That sheet has the only link.
    /// </summary>
    internal static MemoryStream CreateOtherSheet(string sheetKind, string linkKind, string link)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Data");
        var stream = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var workbookPart = document.WorkbookPart!;
            var (sheetPart, rootName) = sheetKind switch
            {
                "chart sheet" => ((OpenXmlPart)workbookPart.AddNewPart<ChartsheetPart>(), "chartsheet"),
                "dialog sheet" => (workbookPart.AddNewPart<DialogsheetPart>(), "dialogsheet"),
                "macro sheet" => (workbookPart.AddNewPart<MacroSheetPart>(), "xm:macrosheet"),
                "international macro sheet" => (workbookPart.AddNewPart<InternationalMacroSheetPart>(), "xm:macrosheet"),
                _ => throw new ArgumentOutOfRangeException(nameof(sheetKind))
            };
            string content;
            switch (linkKind)
            {
                case "drawing":
                    var drawingsPart = sheetPart.AddNewPart<DrawingsPart>();
                    Write(drawingsPart, $"<xdr:wsDr xmlns:xdr='{SheetDrawing}'><xdr:absoluteAnchor><xdr:pos x='0' y='0'/><xdr:ext cx='900' cy='900'/><xdr:sp macro='' textlink='{link}'><xdr:nvSpPr><xdr:cNvPr id='2' name='Shape'/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>");
                    content = $"<drawing r:id='{sheetPart.GetIdOfPart(drawingsPart)}'/>";
                    break;
                case "VML":
                    var vmlPart = sheetPart.AddNewPart<VmlDrawingPart>();
                    Write(vmlPart, $"<xml xmlns:v='urn:schemas-microsoft-com:vml' xmlns:x='urn:schemas-microsoft-com:office:excel'><v:shape id='_x0000_s1025'><x:ClientData ObjectType='Drop'><x:FmlaLink>{link}</x:FmlaLink></x:ClientData></v:shape></xml>");
                    content = $"<legacyDrawing r:id='{sheetPart.GetIdOfPart(vmlPart)}'/>";
                    break;
                case "control":
                    // The SDK reads this part as a ControlPropertiesPart, but it can't create that part here.
                    var controlPart = sheetPart.AddExtendedPart($"{Relationships}/ctrlProp", "application/vnd.ms-excel.controlproperties+xml", ".xml", "rIdX");
                    Write(controlPart, $"<formControlPr xmlns='{Spreadsheet2010}' objectType='Drop' fmlaLink='{link}'/>");
                    content = $"<controls><control shapeId='1025' r:id='rIdX'><controlPr linkedCell='{link}' listFillRange='{link}'/></control></controls>";
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(linkKind));
            }

            Write(sheetPart, $"<{rootName} xmlns='{PackageEditor.Main}' xmlns:xm='http://schemas.microsoft.com/office/excel/2006/main' xmlns:r='{Relationships}'><sheetViews><sheetView workbookViewId='0'/></sheetViews>{content}</{rootName}>");
            workbookPart.Workbook!.Sheets!.Append(new Sheet { Name = "Sheet", SheetId = 100, Id = workbookPart.GetIdOfPart(sheetPart) });
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Read the links of each place. The method reads a part one time, also if the file uses it more than one time. It also checks that the macros and the link of the OLE object are the same as before.
    /// </summary>
    internal static Dictionary<string, List<string>> ReadLinks(MemoryStream stream)
    {
        var links = new Dictionary<string, List<string>>();
        var readParts = new HashSet<OpenXmlPart>();
        using var document = SpreadsheetDocument.Open(stream, false);
        foreach (var (relId, sheetPart) in document.WorkbookPart!.Parts.Select(part => (part.RelationshipId, part.OpenXmlPart)))
        {
            var isChartSheet = sheetPart is ChartsheetPart;
            foreach (var part in GetParts(sheetPart).Append(sheetPart).Where(part => part is WorksheetPart or DialogsheetPart or DrawingsPart or ChartDrawingPart or ControlPropertiesPart or VmlDrawingPart).Where(readParts.Add))
            {
                var text = ReadText(part);
                foreach (var element in XElement.Parse(text.Replace("<br>", "")).DescendantsAndSelf())
                {
                    var name = element.Name.LocalName;
                    switch (name)
                    {
                        case "sp":
                            Add((part is ChartDrawingPart ? "chart/" : element.Parent!.Name.LocalName == "grpSp" ? "grpSp/" : "") + "sp@textlink", element.Attribute("textlink")!.Value);
                            break;
                        case "cameraTool":
                            Add("cameraTool@cellRange", element.Attribute("cellRange")!.Value);
                            break;
                        case "formControlPr":
                            foreach (var attribute in element.Attributes().Where(attribute => attribute.Name.LocalName.StartsWith("fmla")))
                                Add(attribute.Name.LocalName, attribute.Value);
                            break;
                        case "controlPr":
                            Add("controlPr@linkedCell", element.Attribute("linkedCell")!.Value);
                            Add("controlPr@listFillRange", element.Attribute("listFillRange")!.Value);
                            break;
                        case "oleObject" when element.Attribute("link")!.Value != OleLink:
                            throw new InvalidOperationException("The link of the OLE object is different.");
                        case "FmlaMacro" when element.Value != "[0]!Data":
                            throw new InvalidOperationException("The macro is different.");
                        case "FmlaLink" or "FmlaRange" or "FmlaGroup" or "FmlaTxbx" or "FmlaPict":
                            Add(name, element.Value.Trim(' ', '\t', '\r', '\n'));
                            break;
                    }

                    if (element.Attribute("macro") is { Value: not ("" or "[0]!Data") })
                        throw new InvalidOperationException("The macro is different.");
                }
            }

            void Add(string place, string link)
            {
                place = isChartSheet ? "chart sheet: " + place : place;
                if (!links.TryGetValue(place, out var placeLinks))
                    links.Add(place, placeLinks = []);

                placeLinks.Add(link);
            }
        }

        return links;

        static IEnumerable<OpenXmlPart> GetParts(OpenXmlPart part) => part.Parts.SelectMany(child => GetParts(child.OpenXmlPart).Prepend(child.OpenXmlPart));
    }

    /// <summary>
    /// Delete the parts and the links of the other kinds.
    /// </summary>
    internal static void KeepOnly(SpreadsheetDocument document, string kind)
    {
        var workbookPart = document.WorkbookPart!;
        var chartSheetPart = workbookPart.ChartsheetParts.Single();
        workbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Chart").Remove();
        workbookPart.DeletePart(chartSheetPart);

        var formPart = GetSheetPart(workbookPart, "Form");
        var worksheet = formPart.Worksheet!;
        if (kind is "drawing" or "camera")
        {
            var drawingsPart = formPart.DrawingsPart!;
            drawingsPart.DeletePart(drawingsPart.ChartParts.Single());
            foreach (var anchor in drawingsPart.WorksheetDrawing!.ChildElements.ToList())
            {
                if (anchor.Descendants().All(element => element.LocalName != (kind == "camera" ? "cameraTool" : "sp")))
                    anchor.Remove();
            }
        }
        else
        {
            formPart.DeletePart(formPart.DrawingsPart!);
            worksheet.RemoveAllChildren<Drawing>();
        }

        if (!kind.Contains("VML"))
        {
            formPart.DeletePart(formPart.VmlDrawingParts.Single());
            worksheet.RemoveAllChildren<LegacyDrawing>();
        }

        if (kind != "control")
            formPart.DeleteParts(formPart.ControlPropertiesParts);

        if (kind == "ActiveX control")
            Write(formPart.AddNewPart<EmbeddedControlPersistencePart>("application/vnd.ms-office.activeX+xml", "rIdX"), "<ax:ocx xmlns:ax='http://schemas.microsoft.com/office/2006/activeX'/>");
        else
            worksheet.RemoveAllChildren<AlternateContent>();
    }

    /// <summary>
    /// Use some parts of the sheet <c>Form</c> more than one time.
    /// </summary>
    internal static MemoryStream UsePartsAgain(MemoryStream stream, string kind)
    {
        var sheetPartPath = string.Empty;
        var sheetRelId = string.Empty;
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var workbookPart = document.WorkbookPart!;
            var sheets = workbookPart.Workbook!.Sheets!;
            var formPart = GetSheetPart(workbookPart, "Form");
            var otherPart = GetSheetPart(workbookPart, "Other");
            var otherSheet = otherPart.Worksheet!;
            sheetPartPath = formPart.Uri.OriginalString;
            sheetRelId = workbookPart.GetIdOfPart(formPart);
            switch (kind)
            {
                case "drawing in two sheets":
                    otherPart.AddPart(formPart.DrawingsPart!, "rIdD");
                    otherSheet.AddChild(new Drawing { Id = "rIdD" });
                    break;
                case "VML part in two sheets":
                    otherPart.AddPart(formPart.VmlDrawingParts.Single(), "rIdV");
                    otherSheet.AddChild(new LegacyDrawing { Id = "rIdV" });
                    break;
                case "parts of controls in two sheets":
                    foreach (var controlPart in formPart.ControlPropertiesParts)
                        otherPart.AddPart(controlPart);

                    break;
                case "chart in two drawings":
                    workbookPart.ChartsheetParts.Single().DrawingsPart!.AddPart(formPart.DrawingsPart!.ChartParts.Single());
                    break;
                case "sheet part in two sheets":
                    sheets.InsertAfter(new Sheet { Name = "Form 2", SheetId = 50, Id = sheetRelId }, sheets.Elements<Sheet>().Single(sheet => sheet.Name == "Form"));
                    break;
                case "sheet part in two sheets with two relationships":
                    sheets.InsertAfter(new Sheet { Name = "Form 2", SheetId = 50, Id = "rIdS" }, sheets.Elements<Sheet>().Single(sheet => sheet.Name == "Form"));
                    break;
            }
        }

        stream.Position = 0;
        return kind switch
        {
            // The first relationship and the last relationship must have the same result, so the new relationship is at the end.
            "sheet part with two relationships" or "sheet part in two sheets with two relationships" => PackageEditor.Edit(stream, "xl/_rels/workbook.xml.rels", rels =>
                AddRelationships(rels, relationship => relationship.Attribute("Id")!.Value == sheetRelId ? "rIdS" : null)),
            "sheet with two relationships to each part" => PackageEditor.Edit(stream, sheetPartPath[1..].Replace("worksheets/", "worksheets/_rels/") + ".rels", rels =>
                AddRelationships(rels, relationship => relationship.Attribute("Id")!.Value + "x")),
            _ => stream
        };

        static string AddRelationships(string rels, Func<XElement, string> getNewId)
        {
            var root = XElement.Parse(rels);
            foreach (var relationship in root.Elements().ToList())
            {
                if (getNewId(relationship) is not { } newId)
                    continue;

                var copy = new XElement(relationship);
                copy.SetAttributeValue("Id", newId);
                root.Add(copy);
            }

            return root.ToString();
        }
    }

    internal static WorksheetPart GetSheetPart(WorkbookPart workbookPart, string name)
    {
        return (WorksheetPart)workbookPart.GetPartById(workbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == name).Id!);
    }

    internal static string ReadText(OpenXmlPart part)
    {
        using var reader = new StreamReader(part.GetStream());
        return reader.ReadToEnd();
    }

    private static void Write(OpenXmlPart part, string text, Encoding encoding = null)
    {
        using var writer = new StreamWriter(part.GetStream(FileMode.Create), encoding ?? new UTF8Encoding(false));
        writer.Write(text);
    }
}
