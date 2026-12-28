using System;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor that writes the structured references of the workbook. It does not change a reference to a different workbook.
/// </summary>
internal abstract class ColumnReferenceVisitor : CopyVisitor
{
    /// <summary>
    /// The characters of a field name that need a <c>'</c> before them in a structured reference. The first one is
    /// <c>'</c>, so the replacement does not change the new <c>'</c> characters.
    /// </summary>
    private static readonly string[] _quotedCharacters = ["'", "#", "[", "]"];

    /// <summary>
    /// Can a structured reference have the name of the field? The parser does not accept a name that has only spaces.
    /// </summary>
    internal static bool CanReferTo(string fieldName) => !fieldName.AsSpan().Trim(' ').IsEmpty;

    /// <summary>
    /// Get the reference to one column without the name of the table.
    /// </summary>
    internal static string GetColumnReference(string fieldName)
    {
        // The parser ignores a space beside the outer bracket, and it reads a colon as a range of two columns. An outer bracket
        // and @ mean the row of the formula.
        var name = QuoteName(fieldName);
        return HasOuterSpace(name) || name.Contains(':') || name.StartsWith('@') ? $"[[{name}]]" : $"[{name}]";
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

    public override TransformedSymbol ExternalStructureReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }

    private static bool HasOuterSpace(string name) => name.StartsWith(' ') || name.EndsWith(' ');
}
