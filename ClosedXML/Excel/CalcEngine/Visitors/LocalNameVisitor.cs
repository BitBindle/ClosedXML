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
/// It does the same for a function that the formula calls as a value, e.g. <c>CHOOSE(2,SUM,ABS)(-5)</c>.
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
    /// Only a formula with one of these functions can have local names or functions as arguments. Other formulas can only call the
    /// result of a function, see <see cref="HasCallOfValue"/>.
    /// </summary>
    private static readonly string[] Functions = ["LET", "LAMBDA", "GROUPBY", "PIVOTBY", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"];

    /// <summary>
    /// Add the prefix to the local names and to the functions as arguments that don't have it.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    /// <exception cref="ParsingException">The formula is not valid.</exception>
    internal static string AddPrefixes(string formula)
    {
        // Most formulas with a future function don't have these functions or a call of a value, so don't parse them.
        if (!HasCallOfValue(formula) && !System.Array.Exists(Functions, function => formula.Contains(function, StringComparison.OrdinalIgnoreCase)))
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
    private static void FindPositions(Node? node, LocalNames<LocalUse>? names, SortedDictionary<int, (string Prefix, Node? Optional)> positions, bool acceptsFunction = false)
    {
        // Text in brackets is a column, if it is not in the list of the parameters.
        if (node is null || node.OptionalLength > 0)
            return;

        FormulaParser.EnsureSufficientStack();
        var (start, name, isFunction, children, _) = node;
        var isLet = isFunction && IsFunction(name, "LET");
        if (!isLet && !(isFunction && IsFunction(name, "LAMBDA")))
        {
            if (name is not null && LocalNames<LocalUse>.TryGetValue(names, name, out var use) &&
                (!isFunction || !FunctionNames.IsFunction(name)))
            {
                if (!LocalName.HasPrefix(name))
                    positions[start] = (LocalName.Prefix, null);

                // The value of the name can be a function, e.g. LET(f,ABS,f(-2)).
                use.IsCalled |= isFunction || acceptsFunction;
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

            // An argument can be a function if the lambda calls its parameter, e.g. LAMBDA(f,f(-2))(ABS).
            if (node.IsLambdaCall && children[0] is Node { IsFunction: true } lambda && IsFunction(lambda.Name, "LAMBDA"))
            {
                var parameters = FindPositionsInLocalNames(lambda, false, names, positions, false);
                for (var i = 1; i < children.Count; ++i)
                    FindPositions(children[i] as Node, names, positions, i <= parameters.Count && parameters[i - 1].IsCalled);

                return;
            }

            for (var i = 0; i < children.Count; ++i)
                FindPositions(children[i] as Node, names, positions, isStack || i == lambdaParameter || (isChoice && i > 0) || (node.IsLambdaCall && i == 0));

            return;
        }

        FindPositionsInLocalNames(node, isLet, names, positions, acceptsFunction);
    }

    /// <summary>
    /// Find the names in <c>LET</c> or <c>LAMBDA</c>. The arguments of <c>LET</c> are pairs of a name and a value, and then the
    /// result. <c>LAMBDA</c> has only names before the result.
    /// </summary>
    /// <returns>The names in the order of the arguments.</returns>
    private static List<LocalUse> FindPositionsInLocalNames(Node node, bool isLet, LocalNames<LocalUse>? names, SortedDictionary<int, (string Prefix, Node? Optional)> positions, bool acceptsFunction)
    {
        var children = node.Children;
        var uses = new List<LocalUse>();
        var values = new Stack<(Node? Node, LocalNames<LocalUse>? Names, LocalUse Use)>();
        for (var i = 0; i < children.Count - 1; ++i)
        {
            var use = new LocalUse();
            var nameNode = children[i] as Node;
            uses.Add(use);

            // A value can use the names before it.
            if (isLet && ++i < children.Count - 1)
                values.Push((children[i] as Node, names, use));

            // LET has no optional names.
            if (nameNode is not { Name: { } localName, IsFunction: false } || (isLet && nameNode.OptionalLength > 0))
                continue;

            if (nameNode.OptionalLength > 0)
                positions[nameNode.Start] = (LocalName.OptionalPrefix, nameNode);
            else if (!LocalName.HasPrefix(localName) && !LocalName.HasOptionalPrefix(localName))
                positions[nameNode.Start] = (LocalName.Prefix, null);

            names = new LocalNames<LocalUse>(names, LocalName.RemovePrefix(localName), use);
        }

        // Only the parts after a value can call it, so start with the last part. Then one visit of each part is sufficient.
        if (children.Count > 0)
            FindPositions(children[^1] as Node, names, positions, acceptsFunction && isLet);

        while (values.TryPop(out var value))
            FindPositions(value.Node, value.Names, positions, value.Use.IsCalled);

        return uses;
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
    private sealed record Node(int Start, string? Name, bool IsFunction, IReadOnlyList<object?> Children, int OptionalLength = 0)
    {
        /// <summary>
        /// Is the first child a value that the formula calls, e.g. <c>IF(A1,SUM,MAX)(1,2)</c>?
        /// </summary>
        internal bool IsLambdaCall { get; init; }
    }

    /// <summary>
    /// The use of a local name.
    /// </summary>
    private sealed class LocalUse
    {
        /// <summary>
        /// Does a found part of the formula call the value of the name?
        /// </summary>
        internal bool IsCalled { get; set; }
    }
}
