using System;
using System.Collections.Generic;
using System.Text;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Adds the prefix of a file to the names of <c>LET</c> and the parameters of <c>LAMBDA</c>, e.g. <c>LET(x,1,x+y)</c> to
/// <c>LET(_xlpm.x,1,_xlpm.x+y)</c>. The name <c>y</c> can be a defined name, so it stays as it is.
/// </summary>
/// <remarks>
/// A local name can be the name of a function, e.g. <c>LET(max,MAX(A1:A3),MAX(max,1))</c>. The call is a call of the
/// function, unless the value of the local name is a <c>LAMBDA</c>.
/// </remarks>
internal sealed class LocalNameVisitor : CollectVisitor<string>
{
    private static readonly LocalNameVisitor Instance = new();

    /// <summary>
    /// Add the prefix to the local names that don't have it.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    /// <exception cref="ParsingException">The formula is not valid.</exception>
    internal static string AddPrefixes(string formula)
    {
        // Most formulas with a future function don't have these functions, so don't parse them.
        if (!formula.Contains("LET", StringComparison.OrdinalIgnoreCase) && !formula.Contains("LAMBDA", StringComparison.OrdinalIgnoreCase))
            return formula;

        var root = FormulaParser<object?, object?, string>.CellFormulaA1(formula, formula, Instance);
        var positions = new SortedSet<int>();
        FindPositions(root as Node, null, positions);
        if (positions.Count == 0)
            return formula;

        var result = new StringBuilder(formula.Length + positions.Count * LocalName.Prefix.Length);
        var copied = 0;
        foreach (var position in positions)
        {
            result.Append(formula, copied, position - copied).Append(LocalName.Prefix);
            copied = position;
        }

        return result.Append(formula, copied, formula.Length - copied).ToString();
    }

    public override object? Function(string context, SymbolRange range, ReadOnlySpan<char> functionName, IReadOnlyList<object?> arguments)
    {
        return new Node(range.Start, functionName.ToString(), true, arguments);
    }

    public override object? Function(string context, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<object?> args)
    {
        return new Node(range.Start, null, true, args);
    }

    public override object? ExternalFunction(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<object?> arguments)
    {
        return new Node(range.Start, null, true, arguments);
    }

    public override object? ExternalFunction(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> functionName, IReadOnlyList<object?> arguments)
    {
        return new Node(range.Start, null, true, arguments);
    }

    public override object? CellFunction(string context, SymbolRange range, RowCol cell, IReadOnlyList<object?> arguments)
    {
        return new Node(range.Start, null, true, arguments);
    }

    public override object? LambdaCall(string context, SymbolRange range, object? function, IReadOnlyList<object?> arguments)
    {
        return new Node(range.Start, null, true, [function, .. arguments]);
    }

    public override object? Name(string context, SymbolRange range, ReadOnlySpan<char> name)
    {
        return new Node(range.Start, name.ToString(), false, []);
    }

    public override object? BinaryNode(string context, SymbolRange range, BinaryOperation operation, object? leftNode, object? rightNode)
    {
        return leftNode is null && rightNode is null ? null : new Node(range.Start, null, false, [leftNode, rightNode]);
    }

    public override object? Unary(string context, SymbolRange range, UnaryOperation operation, object? node) => node;

    public override object? Nested(string context, SymbolRange range, object? node) => node;

    private static void FindPositions(Node? node, LocalNames<bool>? names, SortedSet<int> positions)
    {
        if (node is null)
            return;

        FormulaParser.EnsureSufficientStack();
        var (start, name, isFunction, children) = node;
        var isLet = isFunction && IsFunction(name, "LET");
        if (!isLet && !(isFunction && IsFunction(name, "LAMBDA")))
        {
            if (name is not null && !LocalName.HasPrefix(name) && LocalNames<bool>.TryGetValue(names, name, out var isLambda) &&
                (!isFunction || isLambda || !FunctionNames.IsFunction(name)))
            {
                positions.Add(start);
            }

            foreach (var child in children)
                FindPositions(child as Node, names, positions);

            return;
        }

        // The arguments of LET are pairs of a name and a value, and then the result. LAMBDA has only names before the
        // result. A value can use the names before it.
        for (var i = 0; i < children.Count; ++i)
        {
            var isName = i < children.Count - 1 && (!isLet || i % 2 == 0);
            if (!isName)
            {
                FindPositions(children[i] as Node, names, positions);
                continue;
            }

            if (children[i] is not Node { Name: { } localName, IsFunction: false } nameNode)
                continue;

            if (!LocalName.HasPrefix(localName))
                positions.Add(nameNode.Start);

            var isLambdaName = false;
            if (isLet)
            {
                var value = children[++i] as Node;
                FindPositions(value, names, positions);

                // If the name has the prefix, the text is from a file. A call of the lambda then has the prefix too.
                isLambdaName = !LocalName.HasPrefix(localName) && IsLambda(value, names);
            }

            names = new LocalNames<bool>(names, LocalName.RemovePrefix(localName), isLambdaName);
        }
    }

    private static bool IsLambda(Node? value, LocalNames<bool>? names)
    {
        if (value?.Name is not { } name)
            return false;

        return value.IsFunction
            ? IsFunction(name, "LAMBDA")
            : LocalNames<bool>.TryGetValue(names, name, out var isLambda) && isLambda;
    }

    private static bool IsFunction(string? name, string function)
    {
        const string futurePrefix = "_xlfn.";
        var text = name.AsSpan();
        if (text.StartsWith(futurePrefix, StringComparison.OrdinalIgnoreCase))
            text = text[futurePrefix.Length..];

        return text.Equals(function, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// A part of a formula that has a name or a function.
    /// </summary>
    /// <param name="Start">The position of the first character in the formula.</param>
    /// <param name="Name">The text of the name or of the function. <c>null</c> if it can't be a local name.</param>
    /// <param name="IsFunction">Is the node a function?</param>
    /// <param name="Children">The arguments of a function or the operands of an operator.</param>
    private sealed record Node(int Start, string? Name, bool IsFunction, IReadOnlyList<object?> Children);
}
