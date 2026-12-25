using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace ClosedXML.Excel.IO;

/// <summary>
/// Converts a package in the strict format ("Strict Open XML Spreadsheet") to the transitional format. The other
/// readers and the writers use only the transitional format.
/// </summary>
/// <remarks>
/// ECMA-376 Part 1 defines the strict format, Part 4 defines the transitional format. The strict format has different
/// namespaces, relationship types and some different values. <see cref="StrictPartConverter"/> converts these.
/// </remarks>
internal static class StrictPackageConverter
{
    private const string NamespaceStart = "purl.oclc.org/ooxml/";
    private static readonly byte[] Utf8NamespaceStart = Encoding.UTF8.GetBytes(NamespaceStart);

    // Without the last byte, which is zero, the bytes are in a little-endian text and in a big-endian text.
    private static readonly byte[] Utf16NamespaceStart = Encoding.Unicode.GetBytes(NamespaceStart)[..^1];

    /// <summary>
    /// Write a transitional copy of the package. The method does not change the source, and it closes no stream.
    /// </summary>
    /// <param name="strictPackage">A stream that can seek.</param>
    /// <param name="transitionalPackage">The stream for the copy.</param>
    internal static void WriteTransitional(Stream strictPackage, Stream transitionalPackage)
    {
        using var source = new ZipArchive(strictPackage, ZipArchiveMode.Read, leaveOpen: true);
        using var target = new ZipArchive(transitionalPackage, ZipArchiveMode.Create, leaveOpen: true);
        using var content = new MemoryStream();
        using var converted = new MemoryStream();
        var xmlNames = GetXmlNames(source);
        foreach (var sourceEntry in source.Entries)
        {
            using var sourceStream = sourceEntry.Open();
            using var targetStream = target.CreateEntry(sourceEntry.FullName).Open();
            if (!xmlNames.Contains("/" + sourceEntry.FullName) && !xmlNames.Contains(Path.GetExtension(sourceEntry.Name)))
            {
                sourceStream.CopyTo(targetStream);
                continue;
            }

            content.SetLength(0);
            sourceStream.CopyTo(content);
            var isStrict = HasStrictNamespace(content.GetBuffer().AsSpan(0, (int)content.Length));
            (isStrict && TryConvert(content, converted) ? converted : content).WriteTo(targetStream);
        }
    }

    /// <summary>
    /// A part can have a DTD or XML that is not valid. The load does not need each part. If the load needs the part, the
    /// reader of the part throws. The content of a VML choice is not always a document, if the choice is at the root.
    /// </summary>
    private static bool TryConvert(MemoryStream content, MemoryStream converted)
    {
        content.Position = 0;
        converted.SetLength(0);
        try
        {
            StrictPartConverter.Convert(content, converted);
            return converted.Length > 0;
        }
        catch (Exception ex) when (ex is XmlException or InvalidOperationException)
        {
            return false;
        }
    }

    /// <summary>
    /// Get the extensions and the names of the parts that have an XML content type. A VML part (<c>.vml</c>) does not
    /// have one. It has no strict form, and it is not always valid XML.
    /// </summary>
    private static HashSet<string> GetXmlNames(ZipArchive package)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".xml", ".rels" };
        if (package.GetEntry("[Content_Types].xml") is not { } entry)
            return names;

        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream);
        foreach (var type in XElement.Load(reader).Elements())
        {
            if (type.Attribute("ContentType")?.Value.EndsWith("xml", StringComparison.OrdinalIgnoreCase) == true)
                names.Add(type.Attribute("PartName")?.Value ?? "." + type.Attribute("Extension")?.Value);
        }

        return names;
    }

    private static bool HasStrictNamespace(ReadOnlySpan<byte> content)
    {
        return content.IndexOf(Utf8NamespaceStart) >= 0 || content.IndexOf(Utf16NamespaceStart) >= 0;
    }
}
