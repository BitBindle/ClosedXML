using System;
using System.Globalization;
using System.Xml;
using ClosedXML.Extensions;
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

    private ExternalLinkReader(XmlTreeReader reader, XLExternalBook book)
    {
        _reader = reader;
        _book = book;
    }

    /// <summary>
    /// Read the book of an external reference.
    /// </summary>
    /// <returns>
    /// <c>null</c>, if the part has no workbook or if the reader can't read it. The other content of the file stays usable, but
    /// a formula with the reference can't be calculated.
    /// </returns>
    internal static XLExternalBook? Read(WorkbookPart workbookPart, ExternalReference reference, Func<OpenXmlPart, XmlTreeReader> createReader)
    {
        if (reference.Id?.Value is not { } id || !workbookPart.TryGetPartById(id, out var part) || part is not ExternalWorkbookPart)
            return null;

        var book = new XLExternalBook();
        try
        {
            using var reader = createReader(part);
            if (new ExternalLinkReader(reader, book).TryRead())
                return book;
        }
        catch (Exception ex) when (ex is XmlException or PartStructureException or ArgumentException)
        {
            // A name of a sheet can also be an error.
        }

        book.Dispose();
        return null;
    }

    private bool TryRead()
    {
        _reader.Open("externalLink", Ns);

        // The link can also be to data of a different program (ddeLink, oleLink).
        if (!_reader.TryOpen("externalBook", Ns))
            return false;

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
                if (_reader.GetOptionalXString("refersTo") is { } refersTo)
                    _book.AddName(_reader.GetXString("name"), _reader.GetOptionalUintAsInt("sheetId"), refersTo.TrimStart('='));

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
        return true;
    }

    private void ReadSheet()
    {
        var sheet = _book.GetSheet(_reader.GetUInt("sheetId")) ?? throw PartStructureException.InvalidAttributeValue();
        sheet.State = _reader.GetOptionalBool("refreshError") == true ? ExternalSheetState.NotRefreshed : ExternalSheetState.HasValues;
        while (_reader.TryOpen("row", Ns))
        {
            while (_reader.TryOpen("cell", Ns))
            {
                var point = _reader.GetOptionalPoint("r") ?? throw PartStructureException.MissingAttribute("r");
                var type = _reader.GetOptionalCellType("t");
                XLCellValue value = Blank.Value;
                if (_reader.TryOpen("v", Ns))
                {
                    value = GetValue(type, _reader.GetContent());
                    _reader.Close("v", Ns);
                }

                sheet.SetCell(point, value);
                _reader.Close("cell", Ns);
            }

            _reader.Close("row", Ns);
        }

        _reader.Close("sheetData", Ns);
    }

    private static XLCellValue GetValue(string? type, string text)
    {
        switch (type)
        {
            case null or "n" when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number):
                return number;
            case "str":
                return XStringConvert.Decode(text);
            case "b" when text.Trim() is "1" or "true":
                return true;
            case "b" when text.Trim() is "0" or "false":
                return false;
            case "e" when XLErrorParser.TryParseError(text.Trim(), out var error):
                return error;
            default:
                throw PartStructureException.IncorrectElementFormat("v");
        }
    }
}
