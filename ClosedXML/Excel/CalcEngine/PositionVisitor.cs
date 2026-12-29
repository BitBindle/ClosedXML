using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using ClosedXML.Excel.CalcEngine.Functions;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Finds out if the result of a lambda depends on the position of a cell. A lambda without such a dependency has the same
/// result for all blank cells, so <c>MAP(A:A,LAMBDA(x,x+1))</c> calculates only one of them.
/// </summary>
internal static class PositionVisitor
{
    /// <summary>
    /// The functions that read the position of a reference, or cells next to it, or that have a different result for each call.
    /// </summary>
    private static readonly HashSet<string> DependentFunctions = new(XLHelper.FunctionComparer)
    {
        "AGGREGATE", "ANCHORARRAY", "AVERAGEIF", "CELL", "COLUMN", "FORMULATEXT", "GETPIVOTDATA", "GROUPBY", "INDIRECT",
        "ISFORMULA", "OFFSET", "PIVOTBY", "RAND", "RANDARRAY", "RANDBETWEEN", "ROW", "SHEET", "SINGLE", "SUBTOTAL", "SUMIF",
    };

    internal static bool IsIndependentOfPosition(string function) => FunctionNames.IsFunction(function) && !DependentFunctions.Contains(function);

    /// <param name="node">The lambda.</param>
    /// <param name="outerNames">The local names that the lambda can use.</param>
    /// <param name="context">The context of the formula that has the lambda.</param>
    internal static bool IsIndependentOfPosition(LambdaNode node, LocalNames<AnyValue>? outerNames, CalcContext context)
    {
        return IsIndependent(node, null, new Scope(outerNames, context));
    }

    private static bool IsIndependent(ValueNode node, LocalNames<object?>? names, Scope scope)
    {
        FormulaParser.EnsureSufficientStack();
        switch (node)
        {
            case ScalarNode or ArrayNode or StructuredReferenceNode or ReferenceNode:
                return true;

            // The formula of a defined name can have each function.
            case NameNode { Prefix: null } name:
                return TryGetFunction(name.Name, names, scope, out var functionValue)
                    ? IsIndependentOfPosition(functionValue)
                    : LocalNames<object?>.TryGetValue(names, name.Name, out _) || scope.IsOuterName(name.Name);

            case UnaryNode { Operation: not (UnaryOp.SpillRange or UnaryOp.ImplicitIntersection) } unary:
                return IsIndependent(unary.Expression, names, scope);

            case BinaryNode { Operation: not (BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersection) } binary:
                return IsIndependent(binary.LeftExpression, names, scope) && IsIndependent(binary.RightExpression, names, scope);

            // A function that Excel does not have is a call of a lambda.
            case FunctionNode { Prefix: null } function:
                return IsIndependentOfPosition(function.Name) && AreIndependent(function, names, scope);

            case LetNode let:
                foreach (var (name, value) in let.Names)
                {
                    if (!IsIndependent(value, names, scope))
                        return false;

                    names = new LocalNames<object?>(names, name, null);
                }

                return IsIndependent(let.Result, names, scope);

            case LambdaNode lambda:
                foreach (var parameter in lambda.Parameters)
                    names = new LocalNames<object?>(names, parameter, null);

                return IsIndependent(lambda.Result, names, scope);

            default:
                return false;
        }
    }

    private static bool AreIndependent(FunctionNode function, LocalNames<object?>? names, Scope scope)
    {
        foreach (var parameter in function.Parameters)
        {
            if (!IsIndependent(parameter, names, scope))
                return false;
        }

        // The value of a local name can be a lambda from outside, so only a lambda in the call is known. An item of an array can also be such
        // a lambda, and a function such as MAP calls it.
        return !LambdaFunctions.CallsLastArgument(function.Name) || function.Parameters[^1] is LambdaNode ||
               (function.Parameters[^1] is NameNode { Prefix: null } name && TryGetFunction(name.Name, names, scope, out var calledFunction) &&
                !LambdaFunctions.CallsLastArgument(calledFunction));
    }

    /// <summary>
    /// Get the function if the name is a function as a value, e.g. <c>SUM</c> or <c>_xleta.SUM</c>.
    /// </summary>
    private static bool TryGetFunction(string name, LocalNames<object?>? names, Scope scope, [NotNullWhen(true)] out string? function)
    {
        function = null;
        if (FunctionLambda.HasPrefix(name))
            function = name[FunctionLambda.Prefix.Length..];
        else if (!LocalNames<object?>.TryGetValue(names, name, out _) && !scope.IsOuterName(name) && scope.Context.IsFunctionValue(name))
            function = name;

        return function is not null;
    }

    /// <summary>
    /// The names that the lambda can use. Only the names matter, not their values.
    /// </summary>
    private readonly record struct Scope(LocalNames<AnyValue>? OuterNames, CalcContext Context)
    {
        internal bool IsOuterName(string name) => LocalNames<AnyValue>.TryGetValue(OuterNames, name, out _);
    }
}
