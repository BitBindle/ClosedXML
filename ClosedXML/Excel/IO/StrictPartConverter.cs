using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;

namespace ClosedXML.Excel.IO;

/// <summary>
/// Converts the XML of one part from the strict format to the transitional format.
/// </summary>
internal sealed class StrictPartConverter
{
    private const string StrictNsStart = "http://purl.oclc.org/ooxml/";
    private const string TransitionalNsStart = "http://schemas.openxmlformats.org/";
    private const string PackageRelationshipsNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string DrawingNsStart = "http://schemas.openxmlformats.org/drawingml/2006/";
    private const string ChartNs = DrawingNsStart + "chart";
    private const string VmlNs = "urn:schemas-microsoft-com:vml";

    private static readonly XmlReaderSettings ReaderSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit
    };

    private static readonly XmlWriterSettings WriterSettings = new()
    {
        Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
        NewLineHandling = NewLineHandling.Entitize
    };

    /// <summary>
    /// The attributes of DrawingML with the type <c>ST_Percentage</c> or with a type that derives from it.
    /// </summary>
    private static readonly HashSet<string> PercentageAttributes = new(StringComparer.Ordinal)
    {
        "a", "amt", "b", "baseline", "bright", "contrast", "d", "endA", "endPos", "fontScale", "g", "l", "lim",
        "lnSpcReduction", "lum", "pos", "r", "sat", "sp", "stA", "stPos", "sx", "sy", "t", "thresh", "val", "zoom",

        // The scales of a SmartArt diagram.
        "custLinFactNeighborX", "custLinFactNeighborY", "custLinFactX", "custLinFactY", "custRadScaleInc",
        "custRadScaleRad", "custScaleX", "custScaleY"
    };

    /// <summary>
    /// The attributes of DrawingML with the type <c>ST_Coordinate</c> or <c>ST_Coordinate32</c>.
    /// </summary>
    private static readonly HashSet<string> CoordinateAttributes = new(StringComparer.Ordinal)
    {
        "b", "bIns", "defTabSz", "dx", "dy", "dz", "h", "hR", "l", "lIns", "marB", "marL", "marR", "marT", "maxX",
        "maxY", "minX", "minY", "pos", "r", "rIns", "rad", "t", "tIns", "tx", "ty", "w", "wR", "x", "y", "z"
    };

    private static readonly (string Name, AbsLengthUnit Unit)[] LengthUnits =
    [
        ("mm", AbsLengthUnit.Millimeter),
        ("cm", AbsLengthUnit.Centimeter),
        ("in", AbsLengthUnit.Inch),
        ("pt", AbsLengthUnit.Point),
        ("pc", AbsLengthUnit.Pica),
        ("pi", AbsLengthUnit.Pica)
    ];

    private readonly XmlReader _reader;
    private readonly XmlWriter _writer;

    /// <summary>
    /// The transitional URI of each strict URI in the part. A sheet has a namespace for each cell.
    /// </summary>
    private readonly Dictionary<string, string> _uris = new(StringComparer.Ordinal);

    /// <summary>
    /// The open <c>AlternateContent</c> elements that the converter replaces with their VML choice. The content of the
    /// choice can use the prefixes that the replaced elements declare, also in a value.
    /// </summary>
    private readonly Stack<(int Depth, List<Attribute> Namespaces)> _replacedElements = new();

    /// <summary>
    /// The start of an <c>AlternateContent</c> element that the converter has not written. The first choice is not known.
    /// </summary>
    private (string Prefix, List<Attribute> Attributes)? _alternateContent;

    /// <summary>
    /// Is the current text the content of an element with the type <c>ST_Coordinate</c>?
    /// </summary>
    private bool _isCoordinateText;

    private StrictPartConverter(XmlReader reader, XmlWriter writer)
    {
        _reader = reader;
        _writer = writer;
    }

    internal static void Convert(Stream strictPart, Stream transitionalPart)
    {
        using var reader = XmlReader.Create(strictPart, ReaderSettings);
        using var writer = XmlWriter.Create(transitionalPart, WriterSettings);
        new StrictPartConverter(reader, writer).Convert();
    }

    /// <summary>
    /// Get the transitional namespace or relationship type. A URI that is not strict stays as it is.
    /// </summary>
    internal static string ToTransitionalUri(string uri)
    {
        if (!uri.StartsWith(StrictNsStart, StringComparison.Ordinal))
            return uri;

        var path = uri[StrictNsStart.Length..];
        var markupLength = path.IndexOf('/');
        if (markupLength < 0)
            return uri;

        return path switch
        {
            "officeDocument/extendedProperties" => TransitionalNsStart + "officeDocument/2006/extended-properties",
            "officeDocument/customProperties" => TransitionalNsStart + "officeDocument/2006/custom-properties",
            "officeDocument/relationships/extendedProperties" => OpenXmlConst.RelationshipsNs + "/extended-properties",
            "officeDocument/relationships/customProperties" => OpenXmlConst.RelationshipsNs + "/custom-properties",
            "officeDocument/relationships/metadata/thumbnail" => PackageRelationshipsNs + "/metadata/thumbnail",
            _ => $"{TransitionalNsStart}{path[..markupLength]}/2006{path[markupLength..]}"
        };
    }

    private void Convert()
    {
        while (_reader.Read())
        {
            switch (_reader.NodeType)
            {
                case XmlNodeType.Element:
                    ConvertElement();
                    break;

                case XmlNodeType.EndElement:
                    ConvertEndElement();
                    break;

                case XmlNodeType.Text:
                    _writer.WriteString(_isCoordinateText ? ConvertLength(_reader.Value, AbsLengthUnit.Emu, 1) : _reader.Value);
                    break;

                case XmlNodeType.CDATA:
                    _writer.WriteCData(_reader.Value);
                    break;

                case XmlNodeType.Whitespace:
                case XmlNodeType.SignificantWhitespace:
                    _writer.WriteWhitespace(_reader.Value);
                    break;

                case XmlNodeType.Comment:
                    _writer.WriteComment(_reader.Value);
                    break;

                case XmlNodeType.ProcessingInstruction:
                    _writer.WriteProcessingInstruction(_reader.Name, _reader.Value);
                    break;
            }
        }
    }

    private void ConvertElement()
    {
        if (_alternateContent is { } alternateContent)
        {
            _alternateContent = null;
            if (IsVmlChoice())
            {
                var namespaces = ReadAttributes();
                namespaces.AddRange(alternateContent.Attributes.Where(outer => !namespaces.Exists(inner => HasSameName(inner, outer))));
                namespaces.RemoveAll(attribute => attribute.Ns != OpenXmlConst.XmlnsNs);
                _replacedElements.Push((_reader.Depth - 1, namespaces));
                return;
            }

            _writer.WriteStartElement(alternateContent.Prefix, "AlternateContent", OpenXmlConst.MarkupCompatibilityNs);
            foreach (var attribute in alternateContent.Attributes)
                WriteAttribute(attribute);
        }

        if (_replacedElements.TryPeek(out var replaced) && _reader.Depth == replaced.Depth + 1)
        {
            // The converter has already written the content of the VML choice.
            SkipElement();
            return;
        }

        if (IsMarkupCompatibility("AlternateContent") && !_reader.IsEmptyElement)
            _alternateContent = (_reader.Prefix, ReadAttributes());
        else
            WriteElement();
    }

    private void ConvertEndElement()
    {
        if (_replacedElements.TryPeek(out var replaced) && _reader.Depth <= replaced.Depth + 1)
        {
            if (_reader.Depth == replaced.Depth)
                _replacedElements.Pop();

            return;
        }

        if (_alternateContent is null)
            _writer.WriteEndElement();

        // An element without a choice has no content.
        _alternateContent = null;
    }

    /// <summary>
    /// The strict format has no VML. Excel writes the reference to a VML part into a choice that requires VML. A
    /// transitional file has the reference without a condition, and the readers do not look for it in a choice.
    /// The fallback is the replacement of the VML shape, for example of a comment. A transitional file does not have it.
    /// </summary>
    private bool IsVmlChoice()
    {
        return IsMarkupCompatibility("Choice") &&
               _reader.GetAttribute("Requires") is { } prefix &&
               _reader.LookupNamespace(prefix.Trim()) == VmlNs;
    }

    private bool IsMarkupCompatibility(string localName)
    {
        return _reader.LocalName == localName && _reader.NamespaceURI == OpenXmlConst.MarkupCompatibilityNs;
    }

    private void SkipElement()
    {
        if (_reader.IsEmptyElement)
            return;

        var depth = _reader.Depth;
        while (_reader.Read() && _reader.Depth > depth)
        {
        }
    }

    private void WriteElement()
    {
        var ns = GetTransitionalUri(_reader.NamespaceURI);
        var localName = _reader.LocalName;
        var isEmpty = _reader.IsEmptyElement;
        _isCoordinateText = localName is "colOff" or "rowOff" && ns.StartsWith(DrawingNsStart, StringComparison.Ordinal);

        if (ns == OpenXmlConst.Main2006SsNs)
        {
            // The borders of a cell. No other element of a workbook has these names.
            localName = localName switch
            {
                "start" => "left",
                "end" => "right",
                _ => localName
            };
        }

        _writer.WriteStartElement(_reader.Prefix, localName, ns);
        foreach (var attribute in GetNamespacesOfReplacedElement())
            WriteAttribute(attribute);

        while (_reader.MoveToNextAttribute())
        {
            var attribute = ReadAttribute();
            if (attribute.Ns.Length > 0)
                WriteAttribute(attribute);
            else if (!IsStrictAttribute(ns, localName, attribute.LocalName))
                WriteAttribute(attribute with { Value = ConvertValue(ns, attribute.LocalName, attribute.Value) });
        }

        _reader.MoveToElement();
        if (isEmpty)
            _writer.WriteEndElement();
    }

    /// <summary>
    /// Get the namespaces that the current element needs, because the converter does not write its parent elements.
    /// </summary>
    private IEnumerable<Attribute> GetNamespacesOfReplacedElement()
    {
        return _replacedElements.TryPeek(out var replaced) && _reader.Depth == replaced.Depth + 2
            ? replaced.Namespaces.Where(attribute => _reader.GetAttribute(attribute.LocalName, attribute.Ns) is null)
            : [];
    }

    private static bool HasSameName(Attribute left, Attribute right)
    {
        return left.LocalName == right.LocalName && left.Ns == right.Ns;
    }

    private List<Attribute> ReadAttributes()
    {
        var attributes = GetNamespacesOfReplacedElement().ToList();
        while (_reader.MoveToNextAttribute())
            attributes.Add(ReadAttribute());

        _reader.MoveToElement();
        return attributes;
    }

    private Attribute ReadAttribute()
    {
        var ns = GetTransitionalUri(_reader.NamespaceURI);

        // The value of an attribute that declares a namespace is a URI.
        var value = ns == OpenXmlConst.XmlnsNs ? GetTransitionalUri(_reader.Value) : _reader.Value;
        return new Attribute(_reader.Prefix, _reader.LocalName, ns, value);
    }

    private void WriteAttribute(Attribute attribute)
    {
        _writer.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.Ns, attribute.Value);
    }

    /// <summary>
    /// This attribute says that the workbook is strict. A transitional workbook does not need it.
    /// </summary>
    private static bool IsStrictAttribute(string ns, string elementName, string attributeName)
    {
        return ns == OpenXmlConst.Main2006SsNs &&
               elementName == "workbook" && attributeName == "conformance";
    }

    private string ConvertValue(string ns, string attributeName, string value)
    {
        // A graphic frame has the type of its content in "uri". A SmartArt diagram has a namespace in "minVer".
        if (attributeName is "uri" or "minVer" || (attributeName == "Type" && ns == PackageRelationshipsNs))
            return GetTransitionalUri(value);

        // Most values of a drawing end with a digit.
        if (value.Length < 2 || char.IsAsciiDigit(value[^1]) || !ns.StartsWith(DrawingNsStart, StringComparison.Ordinal))
            return value;

        if (value[^1] == '%')
            return ConvertPercentage(ns, attributeName, value);

        if (CoordinateAttributes.Contains(attributeName))
            return ConvertLength(value, AbsLengthUnit.Emu, 1);

        // The distance of characters is in hundredths of a point.
        return attributeName == "spc" ? ConvertLength(value, AbsLengthUnit.Point, 100) : value;
    }

    /// <summary>
    /// A percentage of a chart is a number of percents. The other percentages of a drawing are in thousandths of a percent.
    /// </summary>
    private static string ConvertPercentage(string ns, string attributeName, string value)
    {
        if (ns == ChartNs)
            return attributeName == "val" ? value[..^1] : value;

        if (!PercentageAttributes.Contains(attributeName) || !TryParse(value.AsSpan(0, value.Length - 1), out var percents))
            return value;

        return ToInteger(percents * 1000);
    }

    /// <summary>
    /// Convert a length with a unit (<c>ST_UniversalMeasure</c>), for example <c>1.5in</c>. Another value stays as it is.
    /// </summary>
    private static string ConvertLength(string value, AbsLengthUnit unit, int scale)
    {
        foreach (var (name, valueUnit) in LengthUnits)
        {
            if (value.EndsWith(name, StringComparison.Ordinal) &&
                TryParse(value.AsSpan(0, value.Length - name.Length), out var length) &&
                Emu.From(length, valueUnit) is { } emu)
            {
                return ToInteger(emu.To(unit) * scale);
            }
        }

        return value;
    }

    private static bool TryParse(ReadOnlySpan<char> text, out double number)
    {
        return double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out number);
    }

    private static string ToInteger(double value)
    {
        return Math.Round(value, MidpointRounding.AwayFromZero).ToString("F0", CultureInfo.InvariantCulture);
    }

    private string GetTransitionalUri(string uri)
    {
        if (!_uris.TryGetValue(uri, out var transitionalUri))
        {
            transitionalUri = ToTransitionalUri(uri);
            _uris.Add(uri, transitionalUri);
        }

        return transitionalUri;
    }

    private readonly record struct Attribute(string Prefix, string LocalName, string Ns, string Value);
}
