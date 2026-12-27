using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml;
using ClosedXML.Extensions;
using ClosedXML.Graphics;
using ClosedXML.IO;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static ClosedXML.Excel.XLExternalBook;

namespace ClosedXML.Excel.IO;

/// <summary>
/// A reader for the part with the values of a different workbook.
/// </summary>
internal sealed class ExternalLinkReader
{
    private const string Ns = OpenXmlConst.Main2006SsNs;
    private readonly XmlTreeReader _reader;
    private readonly XLExternalBook _book;

    /// <summary>
    /// The text of the last value. The reader does not make a string for each number.
    /// </summary>
    private char[] _valueBuffer = [];

    private ExternalLinkReader(XmlTreeReader reader, XLExternalBook book)
    {
        _reader = reader;
        _book = book;
    }

    /// <summary>
    /// Read the book of an external reference.
    /// </summary>
    /// <returns>
    /// <c>null</c>, if the part has no workbook. If the reader can't read the part, the book has the file, but no values. The other
    /// content of the workbook stays usable, but a formula with the reference can't be calculated.
    /// </returns>
    /// <param name="workbookPart">The part with the reference.</param>
    /// <param name="reference">The external reference.</param>
    /// <param name="createReader">The method that creates the reader of a part.</param>
    /// <param name="graphicEngine">The graphic engine of the workbook.</param>
    /// <param name="programLink">The link to data of a different program, if the part has one. Then the result is <c>null</c>.</param>
    internal static XLExternalBook? Read(WorkbookPart workbookPart, ExternalReference reference, Func<OpenXmlPart, XmlTreeReader> createReader, IXLGraphicEngine? graphicEngine, out XLProgramLink? programLink)
    {
        programLink = null;
        if (reference.Id?.Value is not { } id || !workbookPart.TryGetPartById(id, out var part) || part is not ExternalWorkbookPart)
            return null;

        XLExternalBook? book = null;
        try
        {
            using var reader = createReader(part);
            reader.Open("externalLink", Ns);

            if (!reader.TryOpen("externalBook", Ns))
            {
                programLink = ReadProgramLink(part);
                return null;
            }

            var fileId = reader.GetOptionalString("id", OpenXmlConst.RelationshipsNs);
            var file = part.ExternalRelationships.FirstOrDefault(x => x.Id == fileId);
            book = new XLExternalBook(graphicEngine, file is null ? null : new XLExternalFile(file.Uri, file.RelationshipType));
            new ExternalLinkReader(reader, book).ReadBook();
            return book;
        }
        catch (Exception ex) when (ex is XmlException or PartStructureException or ArgumentException)
        {
            // The add of a sheet throws ArgumentException for a name that is not valid or that occurs two times.
        }

        using (book)
        {
            if (book?.File is not { } unreadableFile)
                return null;

            // A copy of a formula needs the file and the sheets, although the values are not known.
            var unreadableBook = new XLExternalBook(graphicEngine, unreadableFile) { IsReadable = false };
            foreach (var sheet in book.Sheets)
                unreadableBook.AddSheet(sheet.Worksheet.Name);

            return unreadableBook;
        }
    }

    /// <summary>
    /// Read the link to data of a different program (ddeLink, oleLink).
    /// </summary>
    private static XLProgramLink ReadProgramLink(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream);
        reader.MoveToContent();
        return new XLProgramLink(reader.ReadOuterXml(), part.ExternalRelationships.Select(static x => (x.Id, new XLExternalFile(x.Uri, x.RelationshipType))).ToList());
    }

    private void ReadBook()
    {
        if (_reader.TryOpen("sheetNames", Ns))
        {
            while (_reader.TryOpen("sheetName", Ns))
            {
                _book.AddSheet(_reader.GetXString("val"));
                _reader.Close("sheetName", Ns);
            }

            _reader.Close("sheetNames", Ns);
        }

        if (_reader.TryOpen("definedNames", Ns))
        {
            while (_reader.TryOpen("definedName", Ns))
            {
                _book.AddName(_reader.GetXString("name"), _reader.GetOptionalUInt("sheetId"), _reader.GetOptionalXString("refersTo")?.TrimStart('='));
                _reader.Close("definedName", Ns);
            }

            _reader.Close("definedNames", Ns);
        }

        if (_reader.TryOpen("sheetDataSet", Ns))
        {
            while (_reader.TryOpen("sheetData", Ns))
                ReadSheet();

            _reader.Close("sheetDataSet", Ns);
        }

        _reader.Close("externalBook", Ns);
    }

    private void ReadSheet()
    {
        var sheet = _book.GetSheet(_reader.GetUInt("sheetId")) ?? throw PartStructureException.InvalidAttributeValue();
        sheet.State = _reader.GetOptionalBool("refreshError") == true ? ExternalSheetState.NotRefreshed : ExternalSheetState.HasValues;
        var isReadable = true;
        while (_reader.TryOpen("row", Ns))
        {
            while (_reader.TryOpen("cell", Ns))
            {
                var point = _reader.GetOptionalPoint("r") ?? throw PartStructureException.MissingAttribute("r");
                var type = _reader.GetOptionalCellType("t");

                // A text without a value element is an empty text, as in a cell of a worksheet.
                XLCellValue value = type == "str" ? string.Empty : Blank.Value;
                if (_reader.TryOpen("v", Ns))
                {
                    isReadable &= TryGetValue(type, ReadText(), out value);
                    _reader.Close("v", Ns);
                }

                sheet.SetCell(point, value);
                _reader.Close("cell", Ns);
            }

            _reader.Close("row", Ns);
        }

        // The other sheets stay usable.
        if (!isReadable)
            sheet.State = ExternalSheetState.Unreadable;

        _reader.Close("sheetData", Ns);
    }

    private ReadOnlySpan<char> ReadText()
    {
        var length = _reader.GetContent(ref _valueBuffer);
        return _valueBuffer.AsSpan(0, length);
    }

    private static bool TryGetValue(string? type, ReadOnlySpan<char> text, out XLCellValue value)
    {
        value = Blank.Value;
        switch (type)
        {
            case null or "n" when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number):
                value = number;
                return true;
            case "str":
                value = XStringConvert.Decode(text.ToString());
                return true;
            case "b" when text.Trim() is "1" or "true":
                value = true;
                return true;
            case "b" when text.Trim() is "0" or "false":
                value = false;
                return true;
            case "e" when XLErrorParser.TryParseError(text.ToString(), out var error):
                value = error;
                return true;
            default:
                return false;
        }
    }
}
