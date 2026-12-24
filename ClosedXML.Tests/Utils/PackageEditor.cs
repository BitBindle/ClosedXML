using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;

namespace ClosedXML.Tests;

/// <summary>
/// Reads and changes the text of the package parts. A test uses it to create a file that ClosedXML
/// does not write.
/// </summary>
internal static class PackageEditor
{
    public const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>
    /// Save a workbook to a new stream.
    /// </summary>
    public static MemoryStream Save(XLWorkbook workbook, bool validate = true)
    {
        var stream = new MemoryStream();
        workbook.SaveAs(stream, validate);
        return stream;
    }

    /// <summary>
    /// Change the text of a part. If the package has no such part, the change gets an empty text.
    /// </summary>
    public static MemoryStream Edit(MemoryStream stream, string partPath, Func<string, string> change)
    {
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var text = string.Empty;
            if (archive.GetEntry(partPath) is { } entry)
            {
                using (var reader = new StreamReader(entry.Open()))
                    text = reader.ReadToEnd();

                entry.Delete();
            }

            using var writer = new StreamWriter(archive.CreateEntry(partPath).Open());
            writer.Write(change(text));
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Read the root element of a part.
    /// </summary>
    public static XElement Read(MemoryStream stream, string partPath)
    {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using var part = archive.GetEntry(partPath)!.Open();
        return XElement.Load(part);
    }

    /// <summary>
    /// Get the elements of the main namespace with the name as text without namespaces.
    /// </summary>
    public static string[] ReadElements(MemoryStream stream, string partPath, string name)
    {
        return Read(stream, partPath).Descendants(XName.Get(name, Main)).Select(ToText).ToArray();
    }

    private static string ToText(XElement element)
    {
        var copy = new XElement(element);
        foreach (var item in copy.DescendantsAndSelf().ToList())
        {
            item.Name = item.Name.LocalName;
            item.ReplaceAttributes(item.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => new XAttribute(a.Name.LocalName, a.Value)).ToArray<object>());
        }

        return copy.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
    }
}
