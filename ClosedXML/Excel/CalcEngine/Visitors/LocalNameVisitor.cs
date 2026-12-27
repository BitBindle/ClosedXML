using System;
using System.Collections.Generic;
using System.Text;
using ClosedXML.Excel.CalcEngine.Functions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Adds the prefix of a file to the names of <c>LET</c> and the parameters of <c>LAMBDA</c>, e.g. <c>LET(x,1,x+y)</c> to
/// <c>LET(_xlpm.x,1,_xlpm.x+y)</c>. The name <c>y</c> can be a defined name, so it stays as it is. The class also adds the
/// prefix of a function that is an argument, e.g. <c>GROUPBY(A1:A9,B1:B9,SUM)</c> to <c>GROUPBY(A1:A9,B1:B9,_xleta.SUM)</c>.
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
    /// Only a formula with one of these functions can have local names or functions as arguments.
    /// </summary>
    private static readonly string[] Functions = ["LET", "LAMBDA", "GROUPBY", "PIVOTBY", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"];

    /// <summary>
    /// Add the prefix to the local names and to the functions as arguments that don't have it.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    /// <exception cref="ParsingException">The formula is not valid.</exception>
    internal static string AddPrefixes(string formula)
    {
        // Most formulas with a future function don't have these functions, so don't parse them.
        if (!HasCallOfValue(formula) && !System.Array.Exists(Functions, function => formula.Contains(function, StringComparison.OrdinalIgnoreCase)))
            return formula;

        var root = FormulaParser<object?, object?, string>.CellFormulaA1(formula, formula, Instance);
        var positions = new SortedDictionary<int, (string Prefix, Node? Optional)>();
        FindPositions(root as Node, null, positions);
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

    /// <summary>
    /// Can the formula call the result of a function, e.g. <c>CHOOSE(2,SUM,ABS)(5)</c>?
    /// </summary>
    internal static bool HasCallOfValue(string formula) => formula.Contains(")(", StringComparison.Ordinal);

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
        return new Node(range.Start, null, true, [function, .. arguments]) { IsLambdaCall = true };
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
    /// <param name="acceptsFunction">
    /// Does the formula call the value of the part? Only then, the name of a function is the function. In other places, it can be a
    /// defined name, e.g. <c>Rate</c>, and the user can add the defined name after the formula.
    /// </param>
    private static void FindPositions(Node? node, LocalNames<LocalValue?>? names, SortedDictionary<int, (string Prefix, Node? Optional)> positions, bool acceptsFunction = false)
    {
        // Text in brackets is a column, if it is not in the list of the parameters.
        if (node is null || node.OptionalLength > 0)
            return;

        FormulaParser.EnsureSufficientStack();
        var (start, name, isFunction, children, _) = node;
        var isLet = isFunction && IsFunction(name, "LET");
        if (!isLet && !(isFunction && IsFunction(name, "LAMBDA")))
        {
            if (name is not null && LocalNames<LocalValue?>.TryGetValue(names, name, out var localValue) &&
                (!isFunction || !FunctionNames.IsFunction(name)))
            {
                if (!LocalName.HasPrefix(name))
                    positions[start] = (LocalName.Prefix, null);

                // The value of the name can be a function, e.g. LET(f,ABS,f(-2)).
                if (localValue is { IsCalled: false } && (isFunction || acceptsFunction))
                {
                    localValue.IsCalled = true;
                    FindPositions(localValue.Node, localValue.Names, positions, acceptsFunction: true);
                }
            }
            else if (acceptsFunction && !isFunction && name is not null && FunctionNames.IsFunction(name))
            {
                positions[start] = (FunctionLambda.Prefix, null);
            }

            // The functions can also be in HSTACK or VSTACK.
            var lambdaParameter = isFunction && IsFunction(name, "GROUPBY") ? 2 : isFunction && IsFunction(name, "PIVOTBY") ? 3 :
                isFunction && LambdaFunctions.CallsLastArgument(GetFunctionName(name)) ? children.Count - 1 : -1;
            var isStack = acceptsFunction && isFunction && (IsFunction(name, "HSTACK") || IsFunction(name, "VSTACK"));

            // The first argument selects one of the other arguments.
            var isChoice = acceptsFunction && isFunction && (IsFunction(name, "IF") || IsFunction(name, "CHOOSE"));
            for (var i = 0; i < children.Count; ++i)
                FindPositions(children[i] as Node, names, positions, isStack || i == lambdaParameter || (isChoice && i > 0) || (node.IsLambdaCall && i == 0));

            return;
        }

        // The arguments of LET are pairs of a name and a value, and then the result. LAMBDA has only names before the
        // result. A value can use the names before it.
        for (var i = 0; i < children.Count; ++i)
        {
            var isName = i < children.Count - 1 && (!isLet || i % 2 == 0);
            if (!isName)
            {
                FindPositions(children[i] as Node, names, positions, acceptsFunction && isLet && i == children.Count - 1);
                continue;
            }

            if (children[i] is not Node { Name: { } localName, IsFunction: false } nameNode)
                continue;

            if (nameNode.OptionalLength > 0)
            {
                // LET has no optional names.
                if (isLet)
                    continue;

                positions[nameNode.Start] = (LocalName.OptionalPrefix, nameNode);
            }
            else if (!LocalName.HasPrefix(localName) && !LocalName.HasOptionalPrefix(localName))
            {
                positions[nameNode.Start] = (LocalName.Prefix, null);
            }

            LocalValue? value = null;
            if (isLet)
            {
                value = new LocalValue(children[++i] as Node, names);
                FindPositions(value.Node, names, positions);
            }

            names = new LocalNames<LocalValue?>(names, LocalName.RemovePrefix(localName), value);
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
    private sealed record Node(int Start, string? Name, bool IsFunction, IReadOnlyList<object?> Children, int OptionalLength = 0)
    {
        /// <summary>
        /// Is the first child a value that the formula calls, e.g. <c>IF(A1,SUM,MAX)(1,2)</c>?
        /// </summary>
        internal bool IsLambdaCall { get; init; }
    }

    /// <summary>
    /// The value of a name of <c>LET</c>.
    /// </summary>
    /// <param name="Node">The value, or <c>null</c> if it has no name and no function.</param>
    /// <param name="Names">The local names that the value can use.</param>
    private sealed record LocalValue(Node? Node, LocalNames<LocalValue?>? Names)
    {
        /// <summary>
        /// Does a found part of the formula call the value? The method examines the value as a function only one time.
        /// </summary>
        internal bool IsCalled { get; set; }
    }
}
