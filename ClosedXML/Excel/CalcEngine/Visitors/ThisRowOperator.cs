using System;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// The operator <c>@</c> in the brackets of a structured reference means the row of the formula. A user writes <c>T[@Sales]</c>,
/// and a file has <c>T[[#This Row],[Sales]]</c>. The parser does not know the operator. If a file has the operator, Excel
/// repairs the file and removes the table.
/// </summary>
internal static class ThisRowOperator
{
    private const string Operator = "[@";

    /// <summary>
    /// Replace each operator with the text of a file. For example, <c>[@A]</c> becomes <c>[[#This Row],[A]]</c>, and
    /// <c>[@[A]:[B]]</c> becomes <c>[[#This Row],[A]:[B]]</c>.
    /// </summary>
    internal static string Replace(string formula)
    {
        if (!formula.Contains(Operator, StringComparison.Ordinal))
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

                if (text[i..].StartsWith(Operator))
                {
                    replaced.Append(text[copied..i]);
                    AppendReference(replaced, text[(i + Operator.Length)..end].Trim(' '));
                    copied = end + 1;
                }

                i = end;
            }
        }

        return copied == 0 ? formula : replaced.Append(text[copied..]).ToString();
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

    private static void AppendReference(StringBuilder text, ReadOnlySpan<char> columns)
    {
        if (columns.IsEmpty)
            text.Append("[#This Row]");
        else if (columns[0] == '[')
            text.Append("[[#This Row],").Append(columns).Append(']');
        else
            text.Append("[[#This Row],[").Append(columns).Append("]]");
    }
}
