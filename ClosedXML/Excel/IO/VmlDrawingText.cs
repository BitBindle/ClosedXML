using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The text of a VML part. The class has two functions. The first function finds, removes and adds comment shapes in a part that is not
    /// valid XML. Excel writes some shapes with tags that are not valid XML, for example <c>&lt;br&gt;</c>. The second function updates the
    /// links of the shapes to cells in each VML part, also in valid XML. The other text stays as it is.
    /// </summary>
    /// <remarks>
    /// The text has one character for each byte (Latin-1). So the text that stays keeps its bytes in each encoding that
    /// has the characters of ASCII. The class changes UTF-16 to UTF-8.
    /// </remarks>
    internal static partial class VmlDrawingText
    {
        /// <summary>
        /// The characters of Windows-1252 for the bytes 0x80 to 0x9F. Latin-1 has control characters there. Five bytes have no character
        /// in Windows-1252, so they stay.
        /// </summary>
        private const string Windows1252Characters = "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ";

        internal static string Read(Stream stream)
        {
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            var bytes = copy.GetBuffer().AsSpan(0, (int)copy.Length);
            Encoding utf16;
            if (bytes.StartsWith(Encoding.Unicode.Preamble))
                utf16 = Encoding.Unicode;
            else if (bytes.StartsWith(Encoding.BigEndianUnicode.Preamble))
                utf16 = Encoding.BigEndianUnicode;
            else
                return Encoding.Latin1.GetString(bytes);

            // The XML declaration has the name of the old encoding. A text without a declaration is UTF-8.
            var text = utf16.GetString(bytes[utf16.Preamble.Length..]);
            if (text.StartsWith("<?xml ", StringComparison.Ordinal) && text.IndexOf("?>", StringComparison.Ordinal) is > 0 and var end)
                text = text[(end + 2)..];

            return Encoding.Latin1.GetString(Encoding.UTF8.GetBytes(text));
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

        /// <summary>
        /// Removes the comment shapes and their shape types. A text box that is not a comment can use such a shape type.
        /// Then the shape type stays.
        /// </summary>
        internal static string RemoveCommentShapes(string text)
        {
            text = RemoveElements(text, element => IsCommentShape(text, element));
            var usedTypes = TypeRegex().Matches(text).Select(type => type.Groups["value"].Value[1..^1]).ToHashSet();
            return RemoveElements(text, element =>
                IsShapeType(element) &&
                GetAttribute(element.StartTag, "id") is { } id &&
                XLWorkbook.IsCommentShapeTypeId(id) &&
                !usedTypes.Contains("#" + id));
        }

        internal static bool HasShapeType(string text, string id)
        {
            return GetElements(text).Any(element => IsShapeType(element) && GetAttribute(element.StartTag, "id") == id);
        }

        private static string RemoveElements(string text, Func<Element, bool> isRemoved)
        {
            var otherText = new StringBuilder(text.Length);
            var position = 0;
            foreach (var element in GetElements(text).Where(isRemoved))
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
            foreach (var element in GetElements(text).Where(HasCommentShapeType))
            {
                if (ParseShape(text, element) is { } shape && XLWorkbook.IsCommentShape(shape))
                    yield return shape;
            }
        }

        /// <returns>The shape, or <c>null</c> if it is not valid XML.</returns>
        private static XElement? ParseShape(string text, Element element)
        {
            var shape = Encoding.UTF8.GetString(Encoding.Latin1.GetBytes(text[element.Start..element.End]));
            try
            {
                return XElement.Parse($"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">{shape}</xml>").Elements().Single();
            }
            catch (XmlException)
            {
                return null;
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
        /// Does the element of a shape have a formula with a link to cells? The element <c>FmlaMacro</c> has the name of a macro.
        /// </summary>
        internal static bool IsFormula(string localName)
        {
            return localName is "FmlaLink" or "FmlaRange" or "FmlaGroup" or "FmlaTxbx" or "FmlaPict";
        }

        /// <summary>
        /// Does the text have an element with a link to cells?
        /// </summary>
        internal static bool HasFormula(string text) => FormulaRegex().IsMatch(text);

        /// <summary>
        /// Updates the links to cells. The other text stays. A link also stays if it has characters in an encoding that is not
        /// UTF-8 or Windows-1252.
        /// </summary>
        /// <param name="text">The text of the part.</param>
        /// <param name="updateFormula">Gets the new formula from the old formula.</param>
        /// <returns>The new text. It is equal to the old text, if no formula is different.</returns>
        internal static string UpdateFormulas(string text, Func<string, string> updateFormula)
        {
            var hasOtherEncoding = OtherEncodingRegex().IsMatch(text);
            return FormulaRegex().Replace(text, element =>
            {
                var content = element.Groups["formula"];
                if (hasOtherEncoding && !Ascii.IsValid(content.Value))
                    return element.Value;

                if (Decode(content.Value) is not { } formula || updateFormula(formula) is var newFormula && newFormula == formula)
                    return element.Value;

                var start = content.Index - element.Index;
                return $"{element.Value.AsSpan(0, start)}{Encode(newFormula)}{element.Value.AsSpan(start + content.Length)}";
            });
        }

        /// <returns>The text without character references, or <c>null</c> if it is not valid XML.</returns>
        private static string? Decode(string latin1Text)
        {
            var bytes = Encoding.Latin1.GetBytes(latin1Text);
            string text;
            try
            {
                text = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                // The part has a different encoding. Usually, it is Windows-1252 or its subset Latin-1.
                text = string.Create(latin1Text.Length, latin1Text, static (characters, source) =>
                {
                    for (var i = 0; i < source.Length; i++)
                        characters[i] = source[i] is >= '\u0080' and <= '\u009F' ? Windows1252Characters[source[i] - 0x80] : source[i];
                });
            }

            try
            {
                return XElement.Parse($"<f>{text}</f>").Value;
            }
            catch (XmlException)
            {
                return null;
            }
        }

        /// <summary>
        /// Gets the XML text in ASCII, because the encoding of the part is not known.
        /// </summary>
        private static string Encode(string text)
        {
            var xml = new XText(text).ToString();
            var ascii = new StringBuilder(xml.Length);
            foreach (var rune in xml.EnumerateRunes())
            {
                if (rune.IsAscii)
                    ascii.Append((char)rune.Value);
                else
                    ascii.Append(CultureInfo.InvariantCulture, $"&#{rune.Value};");
            }

            return ascii.ToString();
        }

        /// <summary>
        /// Adds elements at the end of the root element.
        /// </summary>
        /// <remarks>
        /// If the root element has no end tag, the method finds the first shape without an end. It removes that shape and
        /// all text after it, because the new elements must not be in that shape. Then it adds the end tag of the root.
        /// </remarks>
        /// <param name="text">The text of the part.</param>
        /// <param name="writeElements">Writes the new elements. The second parameter is the old text that stays.</param>
        /// <returns>The new text, or <c>null</c> if the text has no root element.</returns>
        internal static string? AddElements(string text, Action<XmlWriter, string> writeElements)
        {
            var root = AnyStartTagRegex().Match(text);
            var endOfRootTag = root.Success ? text.IndexOf('>', root.Index) + 1 : 0;
            if (endOfRootTag == 0 || text[endOfRootTag - 2] == '/')
                return null;

            var rootName = root.Value[1..];
            var endOfRoot = FindLastEndTag(text, "xml") ?? FindLastEndTag(text, rootName);
            if (endOfRoot is null)
            {
                endOfRoot = GetEndOfCompleteShapes(text, endOfRootTag);
                text = $"{text.AsSpan(0, endOfRoot.Value)}</{rootName}>";
            }

            // The encoding of the text is not known. In ASCII, the writer makes a character reference of each other character.
            using var stream = new MemoryStream();
            var settings = new XmlWriterSettings { Encoding = Encoding.ASCII, ConformanceLevel = ConformanceLevel.Fragment, OmitXmlDeclaration = true };
            using (var writer = XmlWriter.Create(stream, settings))
                writeElements(writer, text);

            return text.Insert(endOfRoot.Value, Encoding.ASCII.GetString(stream.GetBuffer(), 0, (int)stream.Length));
        }

        /// <summary>
        /// Gets the position before the first shape without an end tag. If all shapes have an end tag, gets the
        /// position after the last of them.
        /// </summary>
        private static int GetEndOfCompleteShapes(string text, int endOfRootTag)
        {
            var endOfShapes = endOfRootTag;
            var openShapes = new Stack<string>();
            foreach (Match tag in ShapeTagRegex().Matches(text, endOfRootTag))
            {
                var name = tag.Groups["name"].Value;
                if (!tag.Groups["end"].Success)
                    openShapes.Push(name);

                var isEnd = tag.Groups["end"].Success || tag.Groups["empty"].Success;
                if (!isEnd || !openShapes.TryPeek(out var openShape) || openShape != name)
                    continue;

                openShapes.Pop();
                if (openShapes.Count == 0)
                    endOfShapes = tag.Index + tag.Length;
            }

            return endOfShapes;
        }

        private static int? FindLastEndTag(string text, string name)
        {
            var endTag = "</" + name;
            var position = text.LastIndexOf(endTag, StringComparison.OrdinalIgnoreCase);
            while (position >= 0)
            {
                if (text.AsSpan(position + endTag.Length).TrimStart(" \t\r\n").StartsWith('>'))
                    return position;

                position = position > 0 ? text.LastIndexOf(endTag, position - 1, StringComparison.OrdinalIgnoreCase) : -1;
            }

            return null;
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

        private static bool IsCommentShape(string text, Element element)
        {
            if (!HasCommentShapeType(element))
                return false;

            if (ParseShape(text, element) is { } shape)
                return XLWorkbook.IsCommentShape(shape);

            // The search can also find client data that is not a child of the shape. Only valid XML shows the difference.
            return ClientDataRegex().Match(text, element.Start, element.End - element.Start) is { Success: true } clientData &&
                   XLWorkbook.IsCommentObjectType(GetAttribute(clientData, "ObjectType"));
        }

        private static bool HasCommentShapeType(Element element)
        {
            return !IsShapeType(element) && XLWorkbook.IsCommentShapeType(GetAttribute(element.StartTag, "type"));
        }

        private static bool IsShapeType(Element element) => element.StartTag.Groups["type"].Length > 0;

        private static string? GetAttribute(Match startTag, string name)
        {
            var names = startTag.Groups["attribute"].Captures;
            for (var i = 0; i < names.Count; i++)
            {
                if (names[i].Value == name)
                    return startTag.Groups["value"].Captures[i].Value[1..^1];
            }

            return null;
        }

        // A character of the text is a byte. The class \s also has the bytes 0x85 and 0xA0, which are a part of some characters in UTF-8, for
        // example of à. So the expressions use only the white space of XML. Each byte from 0x80 can be a part of a name.
        // An attribute value cannot contain the character <. So no match goes past the next tag.
        [GeneratedRegex(
            """<(?<name>(?:[\w.\x80-\xFF-]+:)?shape(?<type>type)?)(?:[ \t\r\n]+(?<attribute>[\w:.\x80-\xFF-]+)[ \t\r\n]*=[ \t\r\n]*(?<value>"[^"<]*"|'[^'<]*'))*[ \t\r\n]*(?<empty>/)?>""",
            RegexOptions.CultureInvariant)]
        private static partial Regex StartTagRegex();

        [GeneratedRegex("""</(?<name>(?:[\w.\x80-\xFF-]+:)?shape(?:type)?)[ \t\r\n]*>""", RegexOptions.CultureInvariant)]
        private static partial Regex EndTagRegex();

        [GeneratedRegex(
            """<(?:[\w.\x80-\xFF-]+:)?ClientData(?:[ \t\r\n]+(?<attribute>[\w:.\x80-\xFF-]+)[ \t\r\n]*=[ \t\r\n]*(?<value>"[^"<]*"|'[^'<]*'))*[ \t\r\n]*/?>""",
            RegexOptions.CultureInvariant)]
        private static partial Regex ClientDataRegex();

        // A group without content is not a match.
        [GeneratedRegex(
            """<(?:(?<end>/)(?:[\w.\x80-\xFF-]+:)?group|(?:[\w.\x80-\xFF-]+:)?group(?:[ \t\r\n]+[\w:.\x80-\xFF-]+[ \t\r\n]*=[ \t\r\n]*(?:"[^"<]*"|'[^'<]*'))*)[ \t\r\n]*>""",
            RegexOptions.CultureInvariant)]
        private static partial Regex GroupTagRegex();

        // The shape elements of VML and the layout, because each of them can be a child of the root element.
        [GeneratedRegex(
            """<(?<end>/)?(?<name>(?:[\w.\x80-\xFF-]+:)?(?:shape|shapetype|shapelayout|group|rect|roundrect|oval|line|polyline|curve|arc|image))(?:[ \t\r\n]+[\w:.\x80-\xFF-]+[ \t\r\n]*=[ \t\r\n]*(?:"[^"<]*"|'[^'<]*'))*[ \t\r\n]*(?<empty>/)?>""",
            RegexOptions.CultureInvariant)]
        private static partial Regex ShapeTagRegex();

        [GeneratedRegex("""<(?:[\w.\x80-\xFF-]+:)?(?<name>[\w.\x80-\xFF-]+)""", RegexOptions.CultureInvariant)]
        private static partial Regex AnyStartTagRegex();

        [GeneratedRegex("""[ \t\r\n](?:id|o:spid)[ \t\r\n]*=[ \t\r\n]*(?<value>"[^"<]*"|'[^'<]*')""", RegexOptions.CultureInvariant)]
        private static partial Regex IdRegex();

        // Excel can write a new line before the formula.
        [GeneratedRegex("""<(?<name>(?:[\w.\x80-\xFF-]+:)?Fmla(?:Link|Range|Group|Txbx|Pict))(?:[ \t\r\n][^<>]*)?>[ \t\r\n]*(?<formula>[^< \t\r\n](?:[^<]*[^< \t\r\n])?)[ \t\r\n]*</\k<name>[ \t\r\n]*>""", RegexOptions.CultureInvariant)]
        private static partial Regex FormulaRegex();

        // The characters of a formula in one of these encodings are known.
        [GeneratedRegex("""\A<\?xml[^>]*[ \t\r\n]encoding[ \t\r\n]*=[ \t\r\n]*["'](?!(?:utf-8|us-ascii|iso-8859-1|windows-1252)["'])""", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase)]
        private static partial Regex OtherEncodingRegex();

        [GeneratedRegex("""[ \t\r\n]type[ \t\r\n]*=[ \t\r\n]*(?<value>"[^"<]*"|'[^'<]*')""", RegexOptions.CultureInvariant)]
        private static partial Regex TypeRegex();

        /// <param name="StartTag">The start tag with the attributes.</param>
        /// <param name="Start">The index of the first character.</param>
        /// <param name="End">The index after the last character.</param>
        private readonly record struct Element(Match StartTag, int Start, int End);
    }
}
