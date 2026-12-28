using System;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// The operator <c>@</c> in the brackets of a structured reference means the row of the formula. A user writes <c>T[@Sales]</c>,
/// and a file has <c>T[[#This Row],[Sales]]</c>. The parser does not know the operator. It reads and writes <c>T[@Sales]</c> as a
/// column with the name <c>@Sales</c>. A formula of the workbook has <c>T[[@Sales]]</c> for such a column, because this text has
/// only one meaning.
/// </summary>
internal static class ThisRowOperator
{
    private const string Operator = "[@";

    /// <summary>
    /// The start of a column with a second pair of brackets.
    /// </summary>
    private const string ColumnStart = "[[@";

    /// <summary>
    /// The text that a user writes for <c>@</c> in a column name. The parser does not read the apostrophe before <c>@</c>.
    /// </summary>
    private const string QuotedOperator = "'@";

    /// <summary>
    /// Replace each operator in the text of a user with the text of a file. For example, <c>[@A]</c> becomes
    /// <c>[[#This Row],[A]]</c>, and <c>[@[A]:[B]]</c> becomes <c>[[#This Row],[A]:[B]]</c>. The column <c>['@A]</c> becomes
    /// <c>[[@A]]</c>. A second call does not change the text.
    /// </summary>
    internal static string Replace(string formula)
    {
        return HasOperator(formula) ? Replace(formula, isUserText: true) : formula;
    }

    /// <summary>
    /// Add the second pair of brackets to each column with <c>@</c> at the start in a text of the parser or of a file. For
    /// example, <c>T[@A]</c> and <c>T['@A]</c> become <c>T[[@A]]</c>.
    /// </summary>
    internal static string AddColumnBrackets(string formula)
    {
        return HasOperator(formula) ? Replace(formula, isUserText: false) : formula;
    }

    /// <summary>
    /// Get the text of a file from a formula of the workbook. For example, <c>T[[@A]]</c> becomes <c>T[@A]</c>, as Excel writes it.
    /// A file has the operator as <c>[#This Row]</c>, so the text has only one meaning there.
    /// </summary>
    internal static string RemoveColumnBrackets(string formula)
    {
        if (!formula.Contains(ColumnStart, StringComparison.Ordinal))
            return formula;

        var text = formula.AsSpan();
        var replaced = new StringBuilder(formula.Length);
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

                if (IsSingleColumn(text[i..(end + 1)]))
                {
                    replaced.Append(text[copied..i]).Append(text[(i + 1)..end]);
                    copied = end + 1;
                }

                i = end;
            }
        }

        return replaced.Append(text[copied..]).ToString();
    }

    /// <summary>
    /// Is the text in the brackets of a reference one column with <c>@</c> at the start and a second pair of brackets, e.g.
    /// <c>[[@A]]</c>?
    /// </summary>
    internal static bool IsSingleColumn(ReadOnlySpan<char> brackets)
    {
        return brackets.StartsWith(ColumnStart) && GetEnd(brackets, 1) == brackets.Length - 2;
    }

    /// <summary>
    /// Does the text of one reference have a column with <c>@</c> at the start, but without an apostrophe before it? The operator
    /// <c>@</c> is only after the first bracket.
    /// </summary>
    internal static bool HasColumnWithoutApostrophe(ReadOnlySpan<char> reference)
    {
        var first = reference.IndexOf('[');
        if (first < 0)
            return false;

        for (var i = first + 1; i < reference.Length; i++)
        {
            // An apostrophe is before a special character of a name.
            if (reference[i] == '\'')
                i++;
            else if (reference[i..].StartsWith(Operator))
                return true;
        }

        return false;
    }

    private static bool HasOperator(string formula)
    {
        return formula.Contains(Operator, StringComparison.Ordinal) || formula.Contains(QuotedOperator, StringComparison.Ordinal);
    }

    private static string Replace(string formula, bool isUserText)
    {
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
                var columns = text[(i + 1)..end];
                if (!isUserText || !columns.StartsWith('@'))
                    AppendColumn(replaced, columns);
                else
                    AppendThisRow(replaced, columns[1..].Trim(' '));

                i = end;
                copied = end + 1;
            }
        }

        return replaced.Append(text[copied..]).ToString();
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

    /// <summary>
    /// Append a reference without the operator.
    /// </summary>
    private static void AppendColumn(StringBuilder text, ReadOnlySpan<char> columns)
    {
        var needsBrackets = columns.StartsWith('@') || columns.StartsWith(QuotedOperator);
        text.Append(needsBrackets ? "[[" : "[");
        AppendNames(text, columns);
        text.Append(needsBrackets ? "]]" : "]");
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
        AppendNames(text, columns);
        text.Append(hasBrackets ? "]" : "]]");
    }

    /// <summary>
    /// Append the names of columns without the apostrophe before <c>@</c>. The parser accepts an apostrophe only before the other
    /// special characters.
    /// </summary>
    private static void AppendNames(StringBuilder text, ReadOnlySpan<char> columns)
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
