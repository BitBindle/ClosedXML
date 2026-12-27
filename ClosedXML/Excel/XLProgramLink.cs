using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// A link to data of a different program (DDE and OLE). ClosedXML does not read the data, but a copy of a formula to a different
/// workbook needs the link.
/// </summary>
/// <param name="content">The XML of the part.</param>
/// <param name="files">The files of the link. The XML refers to them by their id. A DDE link has no file.</param>
internal sealed class XLProgramLink(string content, IReadOnlyList<(string Id, XLExternalFile File)> files)
{
    internal string Content { get; } = content;

    internal IReadOnlyList<(string Id, XLExternalFile File)> Files { get; } = files;

    /// <inheritdoc cref="XLExternalFile.GetForCopy"/>
    internal XLProgramLink GetForCopy(string? sourcePath, string? targetPath)
    {
        return Files.Count == 0 ? this : new XLProgramLink(Content, Files.Select(x => (x.Id, x.File.GetForCopy(sourcePath, targetPath))).ToList());
    }

    /// <summary>
    /// Is the link the same as the link of a different workbook? The files can have different paths, but they must be the same files.
    /// </summary>
    /// <param name="path">The path of the workbook that has this link, or <c>null</c> if it has no file.</param>
    /// <param name="other">The link of the different workbook.</param>
    /// <param name="otherPath">The path of the different workbook, or <c>null</c> if it has no file.</param>
    internal bool IsSameLink(string? path, XLProgramLink other, string? otherPath)
    {
        return Content == other.Content &&
               Files.Count == other.Files.Count &&
               Files.Zip(other.Files).All(x => x.First.Id == x.Second.Id && x.First.File.IsSameFile(path, x.Second.File, otherPath));
    }
}
