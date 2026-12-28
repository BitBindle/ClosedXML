using System;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Adds the name of the table to the structured references that omit it. In the table, a user can write
/// <c>[Sales]</c>. A file has <c>Pastry[Sales]</c>.
/// </summary>
internal sealed class TableNameVisitor(string table) : ColumnReferenceVisitor
{
    /// <summary>
    /// Get the text of a formula for a file.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    /// <param name="sheet">The sheet of the formula.</param>
    /// <param name="point">The cell of the formula.</param>
    /// <returns>The formula. A reference without a table name stays, if the cell is not in a table.</returns>
    internal static string AddTableName(string formula, XLWorksheet sheet, Point point)
    {
        // Most formulas have all names, so don't parse them.
        if (!MightOmitTable(formula) || !sheet.Tables.TryGetTable(point, out var table))
            return formula;

        try
        {
            // The visitor doesn't change a cell reference, so the sheet and the cell of the formula don't matter.
            return FormulaConverter.ModifyA1(formula, string.Empty, 1, 1, new TableNameVisitor(table.Name));
        }
        catch (ParsingException)
        {
            // A cell can have a text that is not a formula.
            return formula;
        }
    }

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.ToText(ctx.Formula, range, string.Concat(table, ctx.Formula.AsSpan(range.Start, range.End - range.Start)));
    }

    public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> tableName, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return TransformedSymbol.CopyOriginal(ctx.Formula, range);
    }

    /// <summary>
    /// Can the formula have a structured reference without the name of the table? A formula also has brackets for the number of
    /// a different workbook, e.g. <c>[1]Sheet1!A1</c>.
    /// </summary>
    private static bool MightOmitTable(ReadOnlySpan<char> formula)
    {
        if (!formula.Contains('['))
            return false;

        for (var i = 0; i < formula.Length; i++)
        {
            var c = formula[i];
            if (c is '"' or '\'')
            {
                // A text, or the name of a sheet.
                var length = formula[(i + 1)..].IndexOf(c);
                if (length < 0)
                    return false;

                i += length + 1;
            }
            else if (c == '[')
            {
                var end = ThisRowOperator.GetEnd(formula, i);
                if (end < 0)
                    return false;

                // The name of a table is before the bracket. A sheet or an exclamation mark is after the number of a workbook.
                var hasTable = i > 0 && IsNameCharacter(formula[i - 1]);
                var isWorkbook = end + 1 < formula.Length && (formula[end + 1] == '!' || IsNameCharacter(formula[end + 1]));
                if (!hasTable && !isWorkbook)
                    return true;

                i = end;
            }
        }

        return false;
    }

    internal static bool IsNameCharacter(char c) => char.IsLetterOrDigit(c) || char.IsSurrogate(c) || c is '_' or '.' or '\\' or '?';
}
