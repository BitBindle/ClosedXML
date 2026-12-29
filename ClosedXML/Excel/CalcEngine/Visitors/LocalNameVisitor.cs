using System;
using System.Collections.Generic;
using System.Text;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Adds the prefix of a file to the names of <c>LET</c> and the parameters of <c>LAMBDA</c>, e.g. <c>LET(x,1,x+y)</c> to
/// <c>LET(_xlpm.x,1,_xlpm.x+y)</c>. The name <c>y</c> can be a defined name, so it stays as it is.
/// An optional parameter has a different prefix, e.g. <c>LAMBDA(x,[y],x)</c> to <c>LAMBDA(_xlpm.x,_xlop.y,_xlpm.x)</c>.
/// </summary>
/// <remarks>
/// A local name can be the name of a function, e.g. <c>LET(max,MAX(A1:A3),MAX(max,1))</c>. The call is a call of the
/// function, also if the value of the local name is a <c>LAMBDA</c>. Excel does the same.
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
        // Most formulas with a future function don't have local names, so don't parse them.
        if (!formula.Contains("LET", StringComparison.OrdinalIgnoreCase) && !formula.Contains("LAMBDA", StringComparison.OrdinalIgnoreCase))
            return formula;

        var root = FormulaParser<object?, object?, string>.CellFormulaA1(formula, formula, Instance);
        var positions = new SortedDictionary<int, (string Prefix, Node? Optional)>();
        FindPositions(root as Node, null, positions);
        return Insert(formula, positions);
    }

    /// <summary>
    /// Add the prefix to the functions that are a value, e.g. <c>TYPE(SUM)</c> to <c>TYPE(_xleta.SUM)</c>. A local name with the text of a
    /// function stays as it is, also if it does not have its prefix.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    /// <param name="isFunctionValue">Is a name that is not a local name the function?</param>
    /// <exception cref="ParsingException">The formula is not valid.</exception>
    internal static string AddFunctionPrefixes(string formula, Func<string, bool> isFunctionValue)
    {
        var root = FormulaParser<object?, object?, string>.CellFormulaA1(formula, formula, Instance);
        var positions = new SortedDictionary<int, (string Prefix, Node? Optional)>();
        FindFunctionValues(root as Node, null, isFunctionValue, positions);
        return Insert(formula, positions);
    }

    private static string Insert(string formula, SortedDictionary<int, (string Prefix, Node? Optional)> positions)
    {
        if (positions.Count == 0)
            return formula;

        var result = new StringBuilder(formula.Length + positions.Count * LocalName.Prefix.Length);
        var copied = 0;
        foreach (var (position, (prefix, optional)) in positions)
        {
            result.Append(formula, copied, position - copied).Append(prefix).Append(optional?.Name);
            copied = position + (optional?.OptionalLength ?? 0);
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

    public override object? StructureReference(string context, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        // An optional parameter has the text of a column in a table.
        return area == StructuredReferenceArea.None && firstColumn.SequenceEqual(lastColumn) && LocalName.IsValid(firstColumn)
            ? new Node(range.Start, firstColumn.ToString(), false, [], range.End - range.Start)
            : null;
    }

    public override object? BinaryNode(string context, SymbolRange range, BinaryOperation operation, object? leftNode, object? rightNode)
    {
        return leftNode is null && rightNode is null ? null : new Node(range.Start, null, false, [leftNode, rightNode]);
    }

    public override object? Unary(string context, SymbolRange range, UnaryOperation operation, object? node) => node;

    public override object? Nested(string context, SymbolRange range, object? node) => node;

    /// <summary>
    /// Find the names that need a prefix.
    /// </summary>
    /// <param name="node">The part of the formula.</param>
    /// <param name="names">The local names that the part can use.</param>
    /// <param name="positions">The positions of the prefixes. The method adds the found positions.</param>
    private static void FindPositions(Node? node, LocalNames<object?>? names, SortedDictionary<int, (string Prefix, Node? Optional)> positions)
    {
        // Text in brackets is a column, if it is not in the list of the parameters.
        if (node is null || node.OptionalLength > 0)
            return;

        FormulaParser.EnsureSufficientStack();
        var (start, name, isFunction, children, _) = node;
        var isLet = isFunction && IsFunction(name, "LET");
        if (isLet || (isFunction && IsFunction(name, "LAMBDA")))
        {
            FindPositionsInLocalNames(children, isLet, names, positions);
            return;
        }

        if (name is not null && !LocalName.HasPrefix(name) && LocalNames<object?>.TryGetValue(names, name, out _) &&
            (!isFunction || !FunctionNames.IsFunction(name)))
            positions[start] = (LocalName.Prefix, null);

        foreach (var child in children)
            FindPositions(child as Node, names, positions);
    }

    /// <summary>
    /// Find the names in <c>LET</c> or <c>LAMBDA</c>. The arguments of <c>LET</c> are pairs of a name and a value, and then the
    /// result. <c>LAMBDA</c> has only names before the result.
    /// </summary>
    private static void FindPositionsInLocalNames(IReadOnlyList<object?> children, bool isLet, LocalNames<object?>? names, SortedDictionary<int, (string Prefix, Node? Optional)> positions)
    {
        for (var i = 0; i < children.Count - 1; ++i)
        {
            var nameNode = children[i] as Node;

            // A value can use the names before it.
            if (isLet && ++i < children.Count - 1)
                FindPositions(children[i] as Node, names, positions);

            // LET has no optional names.
            if (nameNode is not { Name: { } localName, IsFunction: false } || (isLet && nameNode.OptionalLength > 0))
                continue;

            if (nameNode.OptionalLength > 0)
                positions[nameNode.Start] = (LocalName.OptionalPrefix, nameNode);
            else if (!LocalName.HasPrefix(localName) && !LocalName.HasOptionalPrefix(localName))
                positions[nameNode.Start] = (LocalName.Prefix, null);

            names = new LocalNames<object?>(names, LocalName.RemovePrefix(localName), null);
        }

        if (children.Count > 0)
            FindPositions(children[^1] as Node, names, positions);
    }

    private static void FindFunctionValues(Node? node, LocalNames<object?>? names, Func<string, bool> isFunctionValue, SortedDictionary<int, (string Prefix, Node? Optional)> positions)
    {
        // Text in brackets is a column or an optional parameter.
        if (node is null || node.OptionalLength > 0)
            return;

        FormulaParser.EnsureSufficientStack();
        var (start, name, isFunction, children, _) = node;
        if (!isFunction && name is not null && !LocalNames<object?>.TryGetValue(names, name, out _) && isFunctionValue(name))
            positions[start] = (FunctionLambda.Prefix, null);

        var isLet = isFunction && IsFunction(name, "LET");
        var hasNames = isLet || (isFunction && IsFunction(name, "LAMBDA"));
        for (var i = 0; i < children.Count; ++i)
        {
            var child = children[i] as Node;

            // LET has pairs of a name and a value. LAMBDA has only names before the result.
            var isName = hasNames && i < children.Count - 1 && (!isLet || i % 2 == 0);
            if (!isName)
                FindFunctionValues(child, names, isFunctionValue, positions);
            else if (child is { Name: { } localName, IsFunction: false })
            {
                // The value of a name can't use the name.
                if (isLet)
                    FindFunctionValues(children[++i] as Node, names, isFunctionValue, positions);

                names = new LocalNames<object?>(names, LocalName.RemovePrefix(localName), null);
            }
        }
    }

    private static bool IsFunction(string? name, string function)
    {
        return GetFunctionName(name).Equals(function, StringComparison.OrdinalIgnoreCase);
    }

    private static ReadOnlySpan<char> GetFunctionName(string? name)
    {
        const string futurePrefix = "_xlfn.";
        var text = name.AsSpan();
        return text.StartsWith(futurePrefix, StringComparison.OrdinalIgnoreCase) ? text[futurePrefix.Length..] : text;
    }

    /// <summary>
    /// A part of a formula that has a name or a function.
    /// </summary>
    /// <param name="Start">The position of the first character in the formula.</param>
    /// <param name="Name">The text of the name or of the function. <c>null</c> if it can't be a local name.</param>
    /// <param name="IsFunction">Is the node a function?</param>
    /// <param name="Children">The arguments of a function or the operands of an operator.</param>
    /// <param name="OptionalLength">The number of characters of an optional parameter with its brackets, or 0.</param>
    private sealed record Node(int Start, string? Name, bool IsFunction, IReadOnlyList<object?> Children, int OptionalLength = 0);
}
