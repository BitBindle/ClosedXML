using System;
using System.IO;
using System.IO.Compression;
using System.Text;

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
    /// Make a transitional copy of the package. The method does not change the source.
    /// </summary>
    /// <param name="strictPackage">A stream that can seek. The method does not close it.</param>
    /// <returns>The transitional package. The position of the stream is 0.</returns>
    internal static MemoryStream ToTransitional(Stream strictPackage)
    {
        var package = new MemoryStream();
        using (var source = new ZipArchive(strictPackage, ZipArchiveMode.Read, leaveOpen: true))
        using (var target = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        using (var content = new MemoryStream())
        {
            foreach (var sourceEntry in source.Entries)
            {
                content.SetLength(0);
                using (var sourceStream = sourceEntry.Open())
                    sourceStream.CopyTo(content);

                content.Position = 0;
                using var targetStream = target.CreateEntry(sourceEntry.FullName).Open();
                if (IsXml(sourceEntry.Name) && HasStrictNamespace(content.GetBuffer().AsSpan(0, (int)content.Length)))
                    StrictPartConverter.Convert(content, targetStream);
                else
                    content.CopyTo(targetStream);
            }
        }

        package.Position = 0;
        return package;
    }

    /// <summary>
    /// A VML part (<c>.vml</c>) has no strict form, and it is not always valid XML.
    /// </summary>
    private static bool IsXml(string fileName)
    {
        return fileName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
               fileName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
    }

    private static bool HasStrictNamespace(ReadOnlySpan<byte> content)
    {
        return content.IndexOf(Utf8NamespaceStart) >= 0 || content.IndexOf(Utf16NamespaceStart) >= 0;
    }
}
