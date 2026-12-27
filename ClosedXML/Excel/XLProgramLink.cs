using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// A link to data of a different program (DDE and OLE). ClosedXML does not read the data, but a copy of a formula to a different
/// workbook needs the link.
/// </summary>
/// <param name="Content">The XML of the part.</param>
/// <param name="Files">The files of the link. The XML refers to them by their id. A DDE link has no file.</param>
internal sealed record XLProgramLink(string Content, IReadOnlyList<(string Id, XLExternalFile File)> Files)
{
    /// <inheritdoc cref="XLExternalFile.GetForCopy"/>
    internal XLProgramLink GetForCopy(string? sourcePath, string? targetPath)
    {
        return Files.Count == 0 ? this : this with { Files = Files.Select(x => (x.Id, x.File.GetForCopy(sourcePath, targetPath))).ToList() };
    }

    public bool Equals(XLProgramLink? other)
    {
        return other is not null && Content == other.Content && Files.SequenceEqual(other.Files);
    }

    public override int GetHashCode() => HashCode.Combine(Content, Files.Count);
}
