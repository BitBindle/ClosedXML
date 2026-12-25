using System;
using System.Collections.Generic;
using System.Text;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Adds the prefix of a file to the names of <c>LET</c> and the parameters of <c>LAMBDA</c>, e.g. <c>LET(x,1,x+y)</c> to
/// <c>LET(_xlpm.x,1,_xlpm.x+y)</c>. The name <c>y</c> can be a defined name, so it stays as it is. The class also adds the
/// prefix of a function that is an argument, e.g. <c>GROUPBY(A1:A9,B1:B9,SUM)</c> to <c>GROUPBY(A1:A9,B1:B9,_xleta.SUM)</c>.
/// </summary>
/// <remarks>
/// A local name can be the name of a function, e.g. <c>LET(max,MAX(A1:A3),MAX(max,1))</c>. The call is a call of the
/// function, also if the value of the local name is a <c>LAMBDA</c>. Excel does the same.
/// </remarks>
internal sealed class LocalNameVisitor : CollectVisitor<string>
{
    private static readonly LocalNameVisitor Instance = new();

    /// <summary>
    /// Add the prefix to the local names and to the functions as arguments that don't have it.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    /// <exception cref="ParsingException">The formula is not valid.</exception>
    internal static string AddPrefixes(string formula)
    {
        // Most formulas with a future function don't have these functions, so don't parse them.
        if (!formula.Contains("LET", StringComparison.OrdinalIgnoreCase) && !formula.Contains("LAMBDA", StringComparison.OrdinalIgnoreCase) &&
            !formula.Contains("GROUPBY", StringComparison.OrdinalIgnoreCase) && !formula.Contains("PIVOTBY", StringComparison.OrdinalIgnoreCase))
            return formula;

        var root = FormulaParser<object?, object?, string>.CellFormulaA1(formula, formula, Instance);
        var positions = new SortedDictionary<int, string>();
        FindPositions(root as Node, null, positions);
        if (positions.Count == 0)
            return formula;

        var result = new StringBuilder(formula.Length + positions.Count * LocalName.Prefix.Length);
        var copied = 0;
        foreach (var (position, prefix) in positions)
        {
            result.Append(formula, copied, position - copied).Append(prefix);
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

    private static void FindPositions(Node? node, LocalNames<object?>? names, SortedDictionary<int, string> positions, bool acceptsFunction = false)
    {
        if (node is null)
            return;

        FormulaParser.EnsureSufficientStack();
        var (start, name, isFunction, children) = node;
        var isLet = isFunction && IsFunction(name, "LET");
        if (!isLet && !(isFunction && IsFunction(name, "LAMBDA")))
        {
            if (name is not null && !LocalName.HasPrefix(name) && LocalNames<object?>.TryGetValue(names, name, out _) &&
                (!isFunction || !FunctionNames.IsFunction(name)))
            {
                positions[start] = LocalName.Prefix;
            }
            else if (acceptsFunction && !isFunction && name is not null && FunctionNames.IsFunction(name))
            {
                positions[start] = FunctionLambda.Prefix;
            }

            // The functions can also be in HSTACK or VSTACK.
            var lambdaParameter = isFunction && IsFunction(name, "GROUPBY") ? 2 : isFunction && IsFunction(name, "PIVOTBY") ? 3 : -1;
            var isStack = acceptsFunction && isFunction && (IsFunction(name, "HSTACK") || IsFunction(name, "VSTACK"));
            for (var i = 0; i < children.Count; ++i)
                FindPositions(children[i] as Node, names, positions, isStack || i == lambdaParameter);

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
                positions[nameNode.Start] = LocalName.Prefix;

            if (isLet)
                FindPositions(children[++i] as Node, names, positions);

            names = new LocalNames<object?>(names, LocalName.RemovePrefix(localName), null);
        }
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
