using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The text of a VML part that is not valid XML. Excel writes some shapes with tags that are not valid XML, for
    /// example <c>&lt;br&gt;</c>. The class changes only the comment shapes. The other text stays as it is.
    /// </summary>
    /// <remarks>
    /// The text has one character for each byte (Latin-1). So the text that stays keeps its bytes in each encoding.
    /// </remarks>
    internal static partial class VmlDrawingText
    {
        private const string EndOfRoot = "</xml>";

        internal static string Read(Stream stream)
        {
            using var reader = new StreamReader(stream, Encoding.Latin1, detectEncodingFromByteOrderMarks: false, leaveOpen: true);
            return reader.ReadToEnd();
        }

        internal static void Write(Stream stream, string text)
        {
            stream.SetLength(0);
            stream.Write(Encoding.Latin1.GetBytes(text));
        }

        internal static bool HasShapes(string text) => ElementRegex().IsMatch(text);

        internal static string RemoveCommentShapes(string text)
        {
            return ElementRegex().Replace(text, element => IsCommentElement(element) ? string.Empty : element.Value);
        }

        /// <summary>
        /// Gets the comment shapes that are valid XML.
        /// </summary>
        internal static IEnumerable<XElement> GetCommentShapes(string text)
        {
            foreach (var element in ElementRegex().Matches(text).Where(IsCommentShape))
            {
                var shape = Encoding.UTF8.GetString(Encoding.Latin1.GetBytes(element.Value));
                XElement root;
                try
                {
                    root = XElement.Parse($"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">{shape}</xml>");
                }
                catch (XmlException)
                {
                    continue;
                }

                yield return root.Elements().Single();
            }
        }

        internal static IEnumerable<string> GetShapeIds(string text)
        {
            return ElementRegex().Matches(text).Select(element => GetAttribute(element, "id")).OfType<string>();
        }

        /// <summary>
        /// Adds elements at the end of the root element.
        /// </summary>
        /// <returns>The new text, or <c>null</c> if the text has no end of the root element.</returns>
        internal static string? AddElements(string text, Action<XmlWriter> writeElements)
        {
            var endOfRoot = text.LastIndexOf(EndOfRoot, StringComparison.OrdinalIgnoreCase);
            if (endOfRoot < 0)
                return null;

            // The encoding of the text is not known. In ASCII, the writer makes a character reference of each other character.
            using var stream = new MemoryStream();
            var settings = new XmlWriterSettings { Encoding = Encoding.ASCII, ConformanceLevel = ConformanceLevel.Fragment, OmitXmlDeclaration = true };
            using (var writer = XmlWriter.Create(stream, settings))
                writeElements(writer);

            return text.Insert(endOfRoot, Encoding.ASCII.GetString(stream.GetBuffer(), 0, (int)stream.Length));
        }

        private static bool IsCommentElement(Match element)
        {
            return IsCommentShape(element) || (IsShapeType(element) && XLWorkbook.IsCommentShapeTypeId(GetAttribute(element, "id")));
        }

        private static bool IsCommentShape(Match element)
        {
            return !IsShapeType(element) &&
                   GetAttribute(element, "type") is { } type &&
                   type.StartsWith('#') &&
                   XLWorkbook.IsCommentShapeTypeId(type[1..]);
        }

        private static bool IsShapeType(Match element) => element.Groups["type"].Length > 0;

        private static string? GetAttribute(Match element, string name)
        {
            var names = element.Groups["attribute"].Captures;
            for (var i = 0; i < names.Count; i++)
            {
                if (names[i].Value == name)
                    return element.Groups["value"].Captures[i].Value[1..^1];
            }

            return null;
        }

        /// <summary>
        /// A <c>shape</c> or <c>shapetype</c> element with its content. These elements are not in each other.
        /// </summary>
        [GeneratedRegex(
            """<(?<name>(?:[\w.-]+:)?shape(?<type>type)?)(?:\s+(?<attribute>[\w:.-]+)\s*=\s*(?<value>"[^"]*"|'[^']*'))*\s*(?:/>|>.*?</\k<name>\s*>)""",
            RegexOptions.Singleline | RegexOptions.CultureInvariant)]
        private static partial Regex ElementRegex();
    }
}
