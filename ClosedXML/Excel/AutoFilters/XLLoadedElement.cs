using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel.Formatting;
using ClosedXML.Utils;
using DocumentFormat.OpenXml;

namespace ClosedXML.Excel
{
    /// <summary>
    /// An element of a file that the save writes again, with the differential formats that it uses. The save can change the
    /// ids of the formats.
    /// </summary>
    internal sealed class XLLoadedElement
    {
        private const string FormatIdName = "dxfId";

        /// <summary>
        /// The key is the id of the format in the <see cref="Element"/>.
        /// </summary>
        private readonly IReadOnlyDictionary<string, XLDxfValue> _formats;

        private XLLoadedElement(OpenXmlElement element, IReadOnlyDictionary<string, XLDxfValue> formats)
        {
            Element = element;
            _formats = formats;
        }

        /// <summary>
        /// A copy of the element of the file. It has the ids of the file.
        /// </summary>
        internal OpenXmlElement Element { get; }

        internal IEnumerable<XLDxfValue> Formats => _formats.Values;

        /// <summary>
        /// Try to copy an element of a file.
        /// </summary>
        /// <returns><c>false</c> if a format does not exist or the element does not have a namespace that it requires.</returns>
        internal static bool TryLoad(OpenXmlElement element, XLWorkbookStyles styles, [NotNullWhen(true)] out XLLoadedElement? loaded)
        {
            loaded = null;
            if (!OpenXmlHelper.TryCopy(element, out var copy))
                return false;

            var formats = new Dictionary<string, XLDxfValue>();
            foreach (var item in copy.Descendants().Prepend(copy))
            {
                if (GetAttribute(item, FormatIdName) is not { } formatId)
                    continue;

                if (!int.TryParse(formatId, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ||
                    !styles.DifferentialFormats.TryGetValue(id, out var format))
                    return false;

                formats[formatId] = format;
            }

            loaded = new XLLoadedElement(copy, formats);
            return true;
        }

        /// <summary>
        /// Copy the element for a different workbook.
        /// </summary>
        internal XLLoadedElement Copy(XLWorkbookStyles styles)
        {
            var formats = _formats.ToDictionary(static pair => pair.Key, pair => styles.RegisterDxFormat(pair.Value));
            return new XLLoadedElement(Element.CloneNode(true), formats);
        }

        /// <summary>
        /// Create the element for the save.
        /// </summary>
        internal OpenXmlElement ToElement(XLWorkbook.SaveContext context)
        {
            var element = Element.CloneNode(true);
            foreach (var item in element.Descendants().Prepend(element))
            {
                if (GetAttribute(item, FormatIdName) is { } formatId)
                    SetAttribute(item, FormatIdName, context.GetDxfId(_formats[formatId]).ToString(CultureInfo.InvariantCulture));
            }

            return element;
        }

        internal static string? GetAttribute(OpenXmlElement element, string name)
        {
            return element.GetAttributes().FirstOrDefault(a => a.LocalName == name && string.IsNullOrEmpty(a.NamespaceUri)).Value;
        }

        internal static void SetAttribute(OpenXmlElement element, string name, string value)
        {
            element.SetAttribute(new OpenXmlAttribute(name, string.Empty, value));
        }
    }
}
