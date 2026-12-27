using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using ClosedXML.Extensions;
using ClosedXML.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static ClosedXML.Excel.XLExternalBook;
using static ClosedXML.Excel.XLWorkbook;

namespace ClosedXML.Excel.IO;

/// <summary>
/// A writer for the parts with the values of different workbooks and the links to data of a different program. The
/// file of the workbook already has the parts of the load. So the writer only writes the links that a copy of formulas added or
/// changed.
/// </summary>
internal static class ExternalLinkWriter
{
    private static readonly XNamespace Main = OpenXmlConst.Main2006SsNs;
    private static readonly XNamespace Relationships = OpenXmlConst.RelationshipsNs;

    internal static void Write(WorkbookPart workbookPart, IReadOnlyList<XLExternalBook?> books, IReadOnlyDictionary<int, XLProgramLink> programLinks, SaveContext context)
    {
        var workbook = workbookPart.Workbook!;
        var references = workbook.ExternalReferences?.Elements<ExternalReference>().ToList() ?? [];
        for (var i = 0; i < books.Count; i++)
        {
            // A formula has the position of the reference. So the writer can't write a book after a missing one.
            var book = books[i];
            var programLink = programLinks.GetValueOrDefault(i + 1);
            if (i >= references.Count && book?.File is null && programLink is null)
                return;

            if (i >= references.Count && programLink is not null)
            {
                WriteProgramLink(AddPart(workbookPart, context), programLink);
            }
            else if (i >= references.Count)
            {
                var part = AddPart(workbookPart, context);
                var file = part.AddExternalRelationship(book!.File!.RelationshipType, book.File.Path);
                var root = new XElement(Main + "externalLink", new XElement(Main + "externalBook", new XAttribute(Relationships + "id", file.Id)));
                WriteContent(part, root, book);
            }
            else if (book is { Version: > 0 } && workbookPart.GetPartById(references[i].Id!.Value!) is ExternalWorkbookPart part)
            {
                WriteContent(part, Load(part), book);
            }
        }
    }

    private static ExternalWorkbookPart AddPart(WorkbookPart workbookPart, SaveContext context)
    {
        var id = context.RelIdGenerator.GetNext(RelType.Workbook);
        var part = workbookPart.AddNewPart<ExternalWorkbookPart>(id);
        var workbook = workbookPart.Workbook!;
        workbook.ExternalReferences ??= new ExternalReferences();
        workbook.ExternalReferences.AppendChild(new ExternalReference { Id = id });
        return part;
    }

    private static void WriteProgramLink(ExternalWorkbookPart part, XLProgramLink link)
    {
        foreach (var (id, file) in link.Files)
            part.AddExternalRelationship(file.RelationshipType, file.Path, id);

        using var writer = new StreamWriter(part.GetStream(FileMode.Create), XLHelper.NoBomUTF8);
        writer.Write("""<?xml version="1.0" encoding="utf-8"?>""");
        writer.Write(link.Content);
    }

    private static XElement Load(ExternalWorkbookPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream);
        return XElement.Load(reader);
    }

    private static void WriteContent(ExternalWorkbookPart part, XElement root, XLExternalBook book)
    {
        // The element keeps the other content of the file, for example the other paths of the workbook. It also keeps the values of a
        // sheet that the reader could not read.
        var bookElement = root.Element(Main + "externalBook")!;
        var oldSheets = bookElement.Elements(Main + "sheetDataSet").Elements().ToLookup(static x => (int)x.Attribute("sheetId")!);
        bookElement.Elements(Main + "sheetNames").Remove();
        bookElement.Elements(Main + "definedNames").Remove();
        bookElement.Elements(Main + "sheetDataSet").Remove();
        if (book.Sheets.Count > 0)
            bookElement.Add(new XElement(Main + "sheetNames", book.Sheets.Select(sheet => new XElement(Main + "sheetName", new XAttribute("val", Encode(sheet.Worksheet.Name))))));
        if (book.Names.Count > 0)
            bookElement.Add(new XElement(Main + "definedNames", book.Names.Select(GetNameElement)));

        var sheets = book.Sheets
            .SelectMany((sheet, index) => sheet.State is ExternalSheetState.NoValues or ExternalSheetState.Unreadable ? oldSheets[index] : [GetSheetElement(index, sheet)])
            .ToList();
        if (sheets.Count > 0)
            bookElement.Add(new XElement(Main + "sheetDataSet", sheets));

        var settings = new XmlWriterSettings { CloseOutput = true, Encoding = XLHelper.NoBomUTF8 };
        using var xml = XmlWriter.Create(part.GetStream(FileMode.Create), settings);
        root.Save(xml);
    }

    private static XElement GetNameElement((string Name, uint? SheetIndex, string? RefersTo) name)
    {
        return new XElement(
            Main + "definedName",
            new XAttribute("name", Encode(name.Name)),
            name.RefersTo is null ? null : new XAttribute("refersTo", Encode("=" + name.RefersTo)),
            name.SheetIndex is null ? null : new XAttribute("sheetId", name.SheetIndex));
    }

    private static XElement GetSheetElement(int index, ExternalSheet sheet)
    {
        return new XElement(
            Main + "sheetData",
            new XAttribute("sheetId", index),
            sheet.State == ExternalSheetState.NotRefreshed ? new XAttribute("refreshError", 1) : null,
            sheet.GetCells().GroupBy(static x => x.Point.Row).Select(static row => new XElement(
                Main + "row",
                new XAttribute("r", row.Key),
                row.Select(static cell => GetCellElement(cell.Point, cell.Value)))));
    }

    private static XElement GetCellElement(Point point, XLCellValue value)
    {
        var (type, text) = value.Type switch
        {
            XLDataType.Blank => (null, null),
            XLDataType.Boolean => ("b", value.GetBoolean() ? "1" : "0"),
            XLDataType.Text => ("str", Encode(value.GetText())),
            XLDataType.Error => ("e", value.GetError().ToFileString()),
            _ => ((string?)null, value.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture))
        };

        return new XElement(
            Main + "cell",
            new XAttribute("r", point.ToString()),
            type is null ? null : new XAttribute("t", type),
            text is null ? null : new XElement(Main + "v", text.PreserveSpaces() ? new XAttribute(XNamespace.Xml + "space", "preserve") : null, text));
    }

    private static string Encode(string text) => XmlEncoder.EncodeString(text);
}
