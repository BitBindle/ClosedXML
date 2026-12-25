using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ClosedXML.Tests.Utils;

/// <summary>
/// Makes a package in the strict format from a transitional package. The changes are the changes that Excel makes.
/// </summary>
internal static class StrictPackage
{
    public const string StrictNamespaceStart = "http://purl.oclc.org/ooxml/";

    private const string VmlChoiceStart =
        """<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v">""";

    private const string VmlChoiceEnd = "</mc:Choice></mc:AlternateContent>";

    public static MemoryStream FromTransitional(Stream package)
    {
        var strictPackage = new MemoryStream();
        using (var source = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true))
        using (var target = new ZipArchive(strictPackage, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in source.Entries)
            {
                using var sourceStream = entry.Open();
                using var targetStream = target.CreateEntry(entry.FullName).Open();
                if (entry.Name.EndsWith(".xml") || entry.Name.EndsWith(".rels"))
                {
                    using var reader = new StreamReader(sourceStream);
                    using var writer = new StreamWriter(targetStream, new UTF8Encoding(false));
                    writer.Write(ToStrict(entry.Name, reader.ReadToEnd()));
                }
                else
                {
                    sourceStream.CopyTo(targetStream);
                }
            }
        }

        strictPackage.Position = 0;
        return strictPackage;
    }

    /// <summary>
    /// Get the names of the parts that have a namespace or a relationship type of the strict format.
    /// </summary>
    public static IReadOnlyList<string> GetStrictParts(Stream package)
    {
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Where(HasStrictNamespace).Select(entry => entry.FullName).ToList();

        static bool HasStrictNamespace(ZipArchiveEntry entry)
        {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd().Contains(StrictNamespaceStart);
        }
    }

    private static string ToStrict(string partName, string xml)
    {
        xml = Regex.Replace(
            xml,
            "\"http://schemas\\.openxmlformats\\.org/(officeDocument|spreadsheetml|drawingml)/2006/([^\"]+)\"",
            match => $"\"{StrictNamespaceStart}{match.Groups[1].Value}/{ToStrictName(match.Groups[2].Value)}\"");

        if (partName == "workbook.xml")
        {
            xml = Regex.Replace(xml, "<((?:x:)?workbook) ", "<$1 conformance=\"strict\" ");
            xml = Regex.Replace(xml, "<((?:x:)?workbookPr)\\b(?!:)", "<$1 dateCompatibility=\"0\"");
        }

        if (partName == "styles.xml")
            xml = Regex.Replace(Regex.Replace(xml, "(</?(?:\\w+:)?)left\\b(?!=)", "$1start"), "(</?(?:\\w+:)?)right\\b(?!=)", "$1end");

        xml = Regex.Replace(xml, "(<a:(?:alpha|lumMod|lumOff|satMod|shade|spcPct|tint) val=\"-?\\d+)(\\d{3})\"", ToPercentage);
        xml = Regex.Replace(xml, "(<a:gs pos=\"\\d+)(\\d{3})\"", ToPercentage);
        xml = Regex.Replace(xml, "(<c:(?:gapWidth|overlap|hPercent|depthPercent|lblOffset) val=\"-?\\d+)\"", "$1%\"");
        return Regex.Replace(xml, "<(?:\\w+:)?legacyDrawing [^>]*/>", VmlChoiceStart + "$&" + VmlChoiceEnd);

        static string ToPercentage(Match match) => $"{match.Groups[1].Value}.{match.Groups[2].Value}%\"";
    }

    private static string ToStrictName(string transitionalName)
    {
        return transitionalName
            .Replace("extended-properties", "extendedProperties")
            .Replace("custom-properties", "customProperties");
    }
}
