using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Gets the text of a formula that Excel shows to the user, e.g. <c>SORT(A1:A9)</c> for <c>_xlfn._xlws.sort(a1:a9)</c>.
/// </summary>
internal sealed class DisplayTextVisitor : CollectVisitor<DisplayTextVisitor.Changes>
{
    private const string FuturePrefix = "_xlfn.";
    private const string WorksheetPrefix = "_xlws.";
    private const string SingleFunction = "SINGLE";
    private static readonly DisplayTextVisitor Instance = new();

    /// <summary>
    /// The result of an operation. The operator <c>@</c> needs parentheses before it.
    /// </summary>
    private static readonly object Operation = new();

    /// <summary>
    /// Get the text of a formula without the prefixes of a file. The names of functions, the references, the logical values
    /// and the errors are in upper case.
    /// </summary>
    /// <param name="formula">The formula in A1 form without the equals sign.</param>
    internal static string GetText(string formula)
    {
        var changes = new Changes(formula);
        try
        {
            FormulaParser<object?, object?, Changes>.CellFormulaA1(formula, changes, Instance);
        }
        catch (ParsingException)
        {
            return formula;
        }

        return changes.Apply();
    }

    public override object? LogicalNode(Changes context, SymbolRange range, bool value) => context.ToUpper(range);

    public override object? LogicalValue(Changes context, SymbolRange range, bool value) => context.ToUpper(range);

    public override object? ErrorNode(Changes context, SymbolRange range, ReadOnlySpan<char> error) => context.ToUpper(range);

    public override object? ErrorValue(Changes context, SymbolRange range, ReadOnlySpan<char> error) => context.ToUpper(range);

    public override object? NumberNode(Changes context, SymbolRange range, double value) => AddNumber(context, range, value);

    public override object? NumberValue(Changes context, SymbolRange range, double value) => AddNumber(context, range, value);

    public override object? Reference(Changes context, SymbolRange range, ReferenceArea reference) => context.ToUpper(range);

    public override object? SheetReference(Changes context, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return context.ToUpperAfterSheet(range);
    }

    public override object? Reference3D(Changes context, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        return context.ToUpperAfterSheet(range);
    }

    public override object? Name(Changes context, SymbolRange range, ReadOnlySpan<char> name)
    {
        if (name.StartsWith(FunctionLambda.Prefix, StringComparison.OrdinalIgnoreCase))
            context.Replace(range.Start, name.Length, name[FunctionLambda.Prefix.Length..].ToString().ToUpperInvariant());
        else if (LocalName.HasPrefix(name.ToString()))
            context.Replace(range.Start, name.Length, LocalName.RemovePrefix(name.ToString()));
        else if (LocalName.HasOptionalPrefix(name.ToString()))
            context.Replace(range.Start, name.Length, $"[{LocalName.RemovePrefix(name.ToString())}]");

        return null;
    }

    public override object? Function(Changes context, SymbolRange range, ReadOnlySpan<char> functionName, IReadOnlyList<object?> arguments)
    {
        var isFuture = functionName.StartsWith(FuturePrefix, StringComparison.OrdinalIgnoreCase);
        var name = (isFuture ? functionName[FuturePrefix.Length..] : functionName).ToString();
        if (isFuture && name.StartsWith(WorksheetPrefix, StringComparison.OrdinalIgnoreCase))
            name = name[WorksheetPrefix.Length..];

        if (LocalName.HasPrefix(name))
        {
            context.Replace(range.Start, functionName.Length, LocalName.RemovePrefix(name));
        }
        else if (isFuture && arguments.Count == 1 && name.Equals(SingleFunction, StringComparison.OrdinalIgnoreCase))
        {
            // A file has the function for the operator, e.g. _xlfn.SINGLE(A1:A3) for @A1:A3.
            var end = context.Formula.LastIndexOf(')', range.End - 1);
            var start = context.Formula.IndexOf('(', range.Start);
            if (arguments[0] == Operation)
            {
                context.Replace(range.Start, start - range.Start, "@");
            }
            else
            {
                context.Replace(range.Start, start + 1 - range.Start, "@");
                context.Replace(end, 1, string.Empty);
            }
        }
        else if (isFuture || FunctionNames.IsFunction(name))
        {
            context.Replace(range.Start, functionName.Length, name.ToUpperInvariant());
        }

        return null;
    }

    public override object? BinaryNode(Changes context, SymbolRange range, BinaryOperation operation, object? leftNode, object? rightNode) => Operation;

    public override object? Unary(Changes context, SymbolRange range, UnaryOperation operation, object? node) => Operation;

    /// <summary>
    /// Excel stores the value of a number and not its text. The numbers with an exponent in the result keep their text.
    /// </summary>
    private static object? AddNumber(Changes context, SymbolRange range, double value)
    {
        var text = value.ToString("G15", CultureInfo.InvariantCulture);
        if (!text.Contains('E'))
            context.ReplaceTrimmed(range, text);

        return null;
    }

    /// <summary>
    /// The texts that replace parts of a formula.
    /// </summary>
    internal sealed class Changes(string formula)
    {
        private readonly SortedDictionary<int, (int Length, string Text)> _changes = [];

        internal string Formula { get; } = formula;

        internal void Replace(int start, int length, string text) => _changes[start] = (length, text);

        /// <summary>
        /// Replace a part of the formula, but keep the spaces after it.
        /// </summary>
        internal void ReplaceTrimmed(SymbolRange range, string text)
        {
            Replace(range.Start, Formula.AsSpan(range.Start, range.End - range.Start).TrimEnd().Length, text);
        }

        internal object? ToUpper(SymbolRange range)
        {
            Replace(range.Start, range.End - range.Start, Formula[range.Start..range.End].ToUpperInvariant());
            return null;
        }

        internal object? ToUpperAfterSheet(SymbolRange range)
        {
            var start = Formula.LastIndexOf('!', range.End - 1, range.End - range.Start) + 1;
            Replace(start, range.End - start, Formula[start..range.End].ToUpperInvariant());
            return null;
        }

        internal string Apply()
        {
            var result = new StringBuilder(Formula.Length);
            var copied = 0;
            foreach (var (start, (length, text)) in _changes)
            {
                result.Append(Formula, copied, start - copied).Append(text);
                copied = start + length;
            }

            return result.Append(Formula, copied, Formula.Length - copied).ToString();
        }
    }
}
