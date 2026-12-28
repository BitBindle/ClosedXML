using System;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// The operator <c>@</c> in the brackets of a structured reference means the row of the formula. A user writes <c>T[@Sales]</c>,
/// and a file has <c>T[[#This Row],[Sales]]</c>. The parser does not know the operator. In a file, <c>T[@Sales]</c> is a
/// column with the name <c>@Sales</c>.
/// </summary>
internal static class ThisRowOperator
{
    private const string Operator = "[@";

    /// <summary>
    /// The text of <c>@</c> in a column name. A user writes the apostrophe, but the parser and a file do not have it.
    /// </summary>
    private const string QuotedOperator = "'@";

    /// <summary>
    /// Replace each operator in the text of a user with the text of a file. For example, <c>[@A]</c> becomes
    /// <c>[[#This Row],[A]]</c>, and <c>[@[A]:[B]]</c> becomes <c>[[#This Row],[A]:[B]]</c>. If the table has a column with the
    /// name <c>@A</c>, then <c>[@A]</c> stays. It is the text that ClosedXML gives to the user for this column.
    /// </summary>
    /// <param name="formula">The text of the user in A1 or R1C1 form.</param>
    /// <param name="workbook">The workbook with the tables.</param>
    /// <param name="sheet">The sheet of the formula, or null for a formula of the workbook.</param>
    /// <param name="point">The cell of the formula, or null for a formula without a cell.</param>
    internal static string Replace(string formula, XLWorkbook workbook, XLWorksheet? sheet, Point? point)
    {
        if (!formula.Contains(Operator, StringComparison.Ordinal) && !formula.Contains(QuotedOperator, StringComparison.Ordinal))
            return formula;

        var text = formula.AsSpan();
        var replaced = new StringBuilder(formula.Length + 16);
        var copied = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c is '"' or '\'')
            {
                // A text, or the name of a sheet.
                var length = text[(i + 1)..].IndexOf(c);
                if (length < 0)
                    break;

                i += length + 1;
            }
            else if (c == '[')
            {
                var end = GetEnd(text, i);
                if (end < 0)
                    break;

                replaced.Append(text[copied..i]);
                var reference = text[(i + 1)..end];
                if (reference.StartsWith('@') && !IsColumn(reference, FindTable(text[..i], workbook, sheet, point)))
                {
                    AppendThisRow(replaced, reference[1..].Trim(' '));
                }
                else
                {
                    replaced.Append('[');
                    AppendColumns(replaced, reference);
                    replaced.Append(']');
                }

                i = end;
                copied = end + 1;
            }
        }

        return replaced.Append(text[copied..]).ToString();
    }

    /// <param name="formula">The formula up to the bracket of the reference.</param>
    /// <param name="workbook">The workbook with the tables.</param>
    /// <param name="sheet">The sheet of the formula.</param>
    /// <param name="point">The cell of the formula. Its table is the table of a reference without a name.</param>
    private static XLTable? FindTable(ReadOnlySpan<char> formula, XLWorkbook workbook, XLWorksheet? sheet, Point? point)
    {
        var start = formula.Length;
        while (start > 0 && TableNameVisitor.IsNameCharacter(formula[start - 1]))
            start--;

        if (start < formula.Length)
            return workbook.TryGetTable(formula[start..].ToString(), out var namedTable) ? namedTable : null;

        return sheet is not null && point is { } cell && sheet.Tables.TryGetTable(cell, out var table) ? table : null;
    }

    /// <summary>
    /// Does the table have a column with the text of the reference, including the <c>@</c>?
    /// </summary>
    private static bool IsColumn(ReadOnlySpan<char> reference, XLTable? table)
    {
        if (table is null)
            return false;

        var name = new StringBuilder(reference.Length);
        for (var i = 0; i < reference.Length; i++)
        {
            if (reference[i] == '\'' && i + 1 < reference.Length)
                i++;

            name.Append(reference[i]);
        }

        return table.FieldNames.ContainsKey(name.ToString());
    }

    /// <summary>
    /// Find the bracket that closes a bracket.
    /// </summary>
    /// <returns>The position of the bracket, or a negative number.</returns>
    internal static int GetEnd(ReadOnlySpan<char> formula, int start)
    {
        var brackets = 0;
        for (var i = start; i < formula.Length; i++)
        {
            var c = formula[i];

            // An apostrophe in brackets is before a special character of a column name, e.g. T['[a].
            if (c == '\'')
                i++;
            else if (c == '[')
                brackets++;
            else if (c == ']' && --brackets == 0)
                return i;
        }

        return -1;
    }

    private static void AppendThisRow(StringBuilder text, ReadOnlySpan<char> columns)
    {
        if (columns.IsEmpty)
        {
            text.Append("[#This Row]");
            return;
        }

        var hasBrackets = columns[0] == '[';
        text.Append(hasBrackets ? "[[#This Row]," : "[[#This Row],[");
        AppendColumns(text, columns);
        text.Append(hasBrackets ? "]" : "]]");
    }

    /// <summary>
    /// Append the columns without the apostrophe before <c>@</c>. The parser accepts an apostrophe only before the other special
    /// characters.
    /// </summary>
    private static void AppendColumns(StringBuilder text, ReadOnlySpan<char> columns)
    {
        for (var i = 0; i < columns.Length; i++)
        {
            if (columns[i] == '\'' && i + 1 < columns.Length)
            {
                i++;
                if (columns[i] != '@')
                    text.Append('\'');
            }

            text.Append(columns[i]);
        }
    }
}
