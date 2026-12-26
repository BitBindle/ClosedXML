using System;
using System.IO;

namespace ClosedXML.Excel;

/// <summary>
/// The relationship to the file of a different workbook. Two relationships are equal, if they have the same type and the same path.
/// Excel ignores the case of a path.
/// </summary>
/// <param name="Path">The path of the file. It can be relative to the folder of the workbook with the formulas.</param>
/// <param name="RelationshipType">
/// The type of the relationship. Excel has a different type for each kind of path, for example for the folder of its add-ins.
/// </param>
internal sealed record XLExternalFile(Uri Path, string RelationshipType)
{
    private string Text => Path.IsAbsoluteUri ? Path.AbsoluteUri : Path.OriginalString;

    /// <summary>
    /// Get the relationship with an absolute path. A path that is relative to the folder of a workbook does not give the file, because
    /// workbooks in different folders can have the same path for different files.
    /// </summary>
    /// <param name="workbookPath">The path of the workbook with the formulas, or <c>null</c> if the workbook has no file.</param>
    /// <returns>This object, if its path is absolute, if the workbook has no file or if the path is not relative to its folder.</returns>
    internal XLExternalFile GetAbsolute(string? workbookPath)
    {
        if (workbookPath is null || Path.IsAbsoluteUri || !RelationshipType.EndsWith("/externalLinkPath", StringComparison.Ordinal))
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

    public bool Equals(XLExternalFile? other)
    {
        return other is not null && RelationshipType == other.RelationshipType && string.Equals(Text, other.Text, StringComparison.OrdinalIgnoreCase);
    }

    public override int GetHashCode() => HashCode.Combine(RelationshipType, StringComparer.OrdinalIgnoreCase.GetHashCode(Text));
}
