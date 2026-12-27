using System;
using System.IO;

namespace ClosedXML.Excel;

/// <summary>
/// The relationship to the file of a different workbook, or to the file of an OLE link. Two relationships are equal, if
/// they have the same type and the same path. Excel ignores the case of a path.
/// </summary>
/// <param name="Path">The path of the file. It can be relative to the folder of the workbook with the formulas.</param>
/// <param name="RelationshipType">
/// The type of the relationship. Excel has a different type for each kind of path, for example for the folder of its add-ins.
/// </param>
internal sealed record XLExternalFile(Uri Path, string RelationshipType)
{
    /// <summary>
    /// Is a relative path relative to the folder of the workbook? Excel has other types for the paths to its own folders. An OLE link
    /// has the type <c>oleObject</c>.
    /// </summary>
    private bool IsRelativeToFolder => RelationshipType.EndsWith("/externalLinkPath", StringComparison.Ordinal) || RelationshipType.EndsWith("/oleObject", StringComparison.Ordinal);

    private string Text => Path.IsAbsoluteUri ? Path.AbsoluteUri : Path.OriginalString;

    /// <summary>
    /// Get the relationship with an absolute path. Workbooks in different folders can have the same relative path for different files.
    /// </summary>
    /// <param name="workbookPath">The path of the workbook with the formulas, or <c>null</c> if the workbook has no file.</param>
    /// <returns>This object, if its path is absolute, if the workbook has no file or if the path is not relative to its folder.</returns>
    internal XLExternalFile GetAbsolute(string? workbookPath)
    {
        if (workbookPath is null || Path.IsAbsoluteUri || !IsRelativeToFolder)
            return this;

        var folder = System.IO.Path.GetDirectoryName(System.IO.Path.GetFullPath(workbookPath))!;
        var relativePath = Uri.UnescapeDataString(Path.OriginalString);
        if (relativePath.Contains('\0'))
            return this;

        var path = System.IO.Path.GetFullPath(relativePath, folder);

        // The text of the new path must be a URI, because the save writes it to the file.
        return this with { Path = new Uri(new Uri(path).AbsoluteUri) };
    }

    /// <summary>
    /// Get the relationship for a copy of a formula to a different workbook.
    /// </summary>
    /// <param name="sourcePath">The path of the workbook that has this relationship, or <c>null</c> if it has no file.</param>
    /// <param name="targetPath">The path of the workbook of the copy, or <c>null</c> if it has no file.</param>
    /// <returns>This object, if its path has the same meaning in both workbooks. Else the relationship with the absolute path.</returns>
    internal XLExternalFile GetForCopy(string? sourcePath, string? targetPath)
    {
        var absolute = GetAbsolute(sourcePath);
        return absolute == GetAbsolute(targetPath) ? this : absolute;
    }

    /// <summary>
    /// Is the relationship to the same file as the relationship of a different workbook?
    /// </summary>
    /// <param name="path">The path of the workbook that has this relationship, or <c>null</c> if it has no file.</param>
    /// <param name="other">The relationship of the different workbook.</param>
    /// <param name="otherPath">The path of the different workbook, or <c>null</c> if it has no file.</param>
    internal bool IsSameFile(string? path, XLExternalFile other, string? otherPath)
    {
        // Without the folder of one workbook, only the text of a relative path is known. After the save, equal texts are the same file.
        var absolute = GetAbsolute(path);
        return absolute == (absolute.Path.IsAbsoluteUri ? other.GetAbsolute(otherPath) : other);
    }

    public bool Equals(XLExternalFile? other)
    {
        return other is not null && RelationshipType == other.RelationshipType && string.Equals(Text, other.Text, StringComparison.OrdinalIgnoreCase);
    }

    public override int GetHashCode() => HashCode.Combine(RelationshipType, StringComparer.OrdinalIgnoreCase.GetHashCode(Text));
}
