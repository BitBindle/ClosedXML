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

        /// <summary>
        /// Does the root element have an element other than the layout of the shapes?
        /// </summary>
        internal static bool HasShapes(string text)
        {
            var root = AnyStartTagRegex().Match(text);
            var element = root.NextMatch();
            while (element.Success)
            {
                if (element.Groups["name"].Value != "shapelayout")
                    return true;

                // Ignore the content of the layout. If an end is missing, a new search for it can make the method slow.
                var position = text.IndexOf('>', element.Index);
                if (position < 0)
                    return true;

                if (text[position - 1] != '/')
                    position = text.IndexOf($"</{element.Value[1..]}", position, StringComparison.Ordinal);

                if (position < 0)
                    return true;

                element = AnyStartTagRegex().Match(text, position);
            }

            return false;
        }

        internal static string RemoveCommentShapes(string text)
        {
            var otherText = new StringBuilder(text.Length);
            var position = 0;
            foreach (var element in GetElements(text).Where(IsCommentElement))
            {
                otherText.Append(text, position, element.Start - position);
                position = element.End;
            }

            return otherText.Append(text, position, text.Length - position).ToString();
        }

        /// <summary>
        /// Gets the comment shapes that are valid XML.
        /// </summary>
        internal static IEnumerable<XElement> GetCommentShapes(string text)
        {
            foreach (var element in GetElements(text).Where(IsCommentShape))
            {
                var shape = Encoding.UTF8.GetString(Encoding.Latin1.GetBytes(text[element.Start..element.End]));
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

        /// <summary>
        /// Gets the ids of all elements, because a shape can also be a <c>rect</c> or be in a <c>group</c>.
        /// </summary>
        internal static IEnumerable<string> GetShapeIds(string text)
        {
            return IdRegex().Matches(text).Select(id => id.Groups["value"].Value[1..^1]);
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

        /// <summary>
        /// Gets the <c>shape</c> and <c>shapetype</c> elements that are not in a <c>group</c>. These elements are not in
        /// each other. The shape of a comment is not in a group.
        /// </summary>
        /// <remarks>The time increases in proportion to the length of the text, also if elements have no end tag.</remarks>
        private static IEnumerable<Element> GetElements(string text)
        {
            var endTags = EndTagRegex().Matches(text)
                .GroupBy(endTag => endTag.Groups["name"].Value)
                .ToDictionary(group => group.Key, group => new Queue<Match>(group));

            var groups = GetGroups(text);
            var position = 0;
            while (StartTagRegex().Match(text, position) is { Success: true } startTag)
            {
                var endOfGroup = 0;
                while (groups.TryPeek(out var group) && group.Start < startTag.Index)
                    endOfGroup = Math.Max(endOfGroup, groups.Dequeue().End);

                if (startTag.Index < endOfGroup)
                {
                    position = endOfGroup;
                    continue;
                }

                position = startTag.Index + startTag.Length;
                if (startTag.Groups["empty"].Success)
                {
                    yield return new Element(startTag, startTag.Index, position);
                    continue;
                }

                if (!endTags.TryGetValue(startTag.Groups["name"].Value, out var endTagsOfName))
                    continue;

                while (endTagsOfName.TryPeek(out var endTag) && endTag.Index < position)
                    endTagsOfName.Dequeue();

                if (!endTagsOfName.TryDequeue(out var endOfElement))
                    continue;

                position = endOfElement.Index + endOfElement.Length;
                yield return new Element(startTag, startTag.Index, position);
            }
        }

        /// <summary>
        /// Gets the <c>group</c> elements that have a start tag and an end tag, in the order of the start tags.
        /// </summary>
        private static Queue<(int Start, int End)> GetGroups(string text)
        {
            var groups = new List<(int Start, int End)>();
            var starts = new Stack<int>();
            foreach (Match tag in GroupTagRegex().Matches(text))
            {
                if (!tag.Groups["end"].Success)
                    starts.Push(tag.Index);
                else if (starts.TryPop(out var start))
                    groups.Add((start, tag.Index + tag.Length));
            }

            return new Queue<(int Start, int End)>(groups.OrderBy(group => group.Start));
        }

        private static bool IsCommentElement(Element element)
        {
            return IsCommentShape(element) || (IsShapeType(element) && XLWorkbook.IsCommentShapeTypeId(GetAttribute(element, "id")));
        }

        private static bool IsCommentShape(Element element)
        {
            return !IsShapeType(element) &&
                   GetAttribute(element, "type") is { } type &&
                   type.StartsWith('#') &&
                   XLWorkbook.IsCommentShapeTypeId(type[1..]);
        }

        private static bool IsShapeType(Element element) => element.StartTag.Groups["type"].Length > 0;

        private static string? GetAttribute(Element element, string name)
        {
            var names = element.StartTag.Groups["attribute"].Captures;
            for (var i = 0; i < names.Count; i++)
            {
                if (names[i].Value == name)
                    return element.StartTag.Groups["value"].Captures[i].Value[1..^1];
            }

            return null;
        }

        // An attribute value cannot contain the character <. So no match goes past the next tag.
        [GeneratedRegex(
            """<(?<name>(?:[\w.-]+:)?shape(?<type>type)?)(?:\s+(?<attribute>[\w:.-]+)\s*=\s*(?<value>"[^"<]*"|'[^'<]*'))*\s*(?<empty>/)?>""",
            RegexOptions.CultureInvariant)]
        private static partial Regex StartTagRegex();

        [GeneratedRegex("""</(?<name>(?:[\w.-]+:)?shape(?:type)?)\s*>""", RegexOptions.CultureInvariant)]
        private static partial Regex EndTagRegex();

        // A group without content is not a match.
        [GeneratedRegex(
            """<(?:(?<end>/)(?:[\w.-]+:)?group|(?:[\w.-]+:)?group(?:\s+[\w:.-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*>""",
            RegexOptions.CultureInvariant)]
        private static partial Regex GroupTagRegex();

        [GeneratedRegex("""<(?:[\w.-]+:)?(?<name>[\w.-]+)""", RegexOptions.CultureInvariant)]
        private static partial Regex AnyStartTagRegex();

        [GeneratedRegex("""\s(?:id|o:spid)\s*=\s*(?<value>"[^"<]*"|'[^'<]*')""", RegexOptions.CultureInvariant)]
        private static partial Regex IdRegex();

        /// <param name="StartTag">The start tag with the attributes.</param>
        /// <param name="Start">The index of the first character.</param>
        /// <param name="End">The index after the last character.</param>
        private readonly record struct Element(Match StartTag, int Start, int End);
    }
}
