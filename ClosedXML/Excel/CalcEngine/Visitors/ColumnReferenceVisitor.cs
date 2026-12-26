using System;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that writes structured references. The text of a reference means the same columns after the next parse.
/// </summary>
internal abstract class ColumnReferenceVisitor : CopyVisitor
{
    /// <summary>
    /// The characters of a field name that need a <c>'</c> before them in a structured reference. The first one is
    /// <c>'</c>, so the replacement does not change the new <c>'</c> characters.
    /// </summary>
    private static readonly string[] _quotedCharacters = ["'", "#", "[", "]"];

    /// <summary>
    /// Can a structured reference have the name of the field? The parser reads a name with a colon as two columns. It does not
    /// accept a name that has only white space.
    /// </summary>
    internal static bool CanReferTo(string fieldName) => !string.IsNullOrWhiteSpace(fieldName) && !fieldName.Contains(':');

    /// <summary>
    /// Get the reference to one column without the name of the table.
    /// </summary>
    internal static string GetColumnReference(string fieldName)
    {
        // The parser ignores a space beside the outer bracket.
        var name = QuoteName(fieldName);
        return HasOuterSpace(name) ? $"[[{name}]]" : $"[{name}]";
    }

    /// <summary>
    /// Get the text that a structured reference has for the name of the field.
    /// </summary>
    internal static string QuoteName(string fieldName)
    {
        foreach (var character in _quotedCharacters)
            fieldName = fieldName.Replace(character, "'" + character);

        return fieldName;
    }

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return KeepOuterSpaces(ctx, range, NeedsInnerBrackets(area, firstColumn, lastColumn)
            ? GetColumnReference(firstColumn.ToString())
            : base.StructureReference(ctx, range, area, firstColumn, lastColumn).ToString());
    }

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return KeepOuterSpaces(ctx, range, NeedsInnerBrackets(area, firstColumn, lastColumn)
            ? $"{table}{GetColumnReference(firstColumn.ToString())}"
            : base.StructureReference(ctx, range, table, area, firstColumn, lastColumn).ToString());
    }

    public override TransformedSymbol ExternalStructureReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }

    /// <summary>
    /// Replace a structured reference. Its range can have the spaces around it, and a space can be the intersection operator.
    /// </summary>
    protected static TransformedSymbol KeepOuterSpaces(ModContext ctx, SymbolRange range, string reference)
    {
        var text = ctx.Formula.AsSpan(range.Start, range.End - range.Start);
        var start = text[..^text.TrimStart().Length];
        var end = text[text.TrimEnd().Length..];
        return TransformedSymbol.ToText(ctx.Formula, range, string.Concat(start, reference, end));
    }

    private static bool NeedsInnerBrackets(StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return area == StructuredReferenceArea.None && HasOuterSpace(firstColumn) && firstColumn.SequenceEqual(lastColumn);
    }

    private static bool HasOuterSpace(ReadOnlySpan<char> name) => name.StartsWith(' ') || name.EndsWith(' ');
}
