using System;
using System.Collections.Generic;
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
    internal static bool IsIndependentOfPosition(LambdaNode node, LocalNames<AnyValue>? outerNames)
    {
        // Only the names matter, not their values.
        return IsIndependent(node, null, name => LocalNames<AnyValue>.TryGetValue(outerNames, name, out _));
    }

    private static bool IsIndependent(ValueNode node, LocalNames<object?>? names, Func<string, bool> isOuterName)
    {
        FormulaParser.EnsureSufficientStack();
        switch (node)
        {
            case ScalarNode or ArrayNode or StructuredReferenceNode or ReferenceNode:
                return true;

            // The formula of a defined name can have each function.
            case NameNode { Prefix: null } name:
                return FunctionLambda.HasPrefix(name.Name)
                    ? IsIndependentOfPosition(name.Name[FunctionLambda.Prefix.Length..])
                    : LocalNames<object?>.TryGetValue(names, name.Name, out _) || isOuterName(name.Name);

            case UnaryNode { Operation: not (UnaryOp.SpillRange or UnaryOp.ImplicitIntersection) } unary:
                return IsIndependent(unary.Expression, names, isOuterName);

            case BinaryNode { Operation: not (BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersection) } binary:
                return IsIndependent(binary.LeftExpression, names, isOuterName) && IsIndependent(binary.RightExpression, names, isOuterName);

            // A function that Excel does not have is a call of a lambda.
            case FunctionNode { Prefix: null } function:
                return IsIndependentOfPosition(function.Name) && AreIndependent(function, names, isOuterName);

            case LetNode let:
                foreach (var (name, value) in let.Names)
                {
                    if (!IsIndependent(value, names, isOuterName))
                        return false;

                    names = new LocalNames<object?>(names, name, null);
                }

                return IsIndependent(let.Result, names, isOuterName);

            case LambdaNode lambda:
                foreach (var parameter in lambda.Parameters)
                    names = new LocalNames<object?>(names, parameter, null);

                return IsIndependent(lambda.Result, names, isOuterName);

            default:
                return false;
        }
    }

    private static bool AreIndependent(FunctionNode function, LocalNames<object?>? names, Func<string, bool> isOuterName)
    {
        foreach (var parameter in function.Parameters)
        {
            if (!IsIndependent(parameter, names, isOuterName))
                return false;
        }

        // The value of a local name can be a lambda from outside, so only a lambda in the call is known. An item of an array can also be such
        // a lambda, and a function such as MAP calls it.
        return !LambdaFunctions.CallsLastArgument(function.Name) || function.Parameters[^1] is LambdaNode ||
               (function.Parameters[^1] is NameNode name && FunctionLambda.HasPrefix(name.Name) &&
                !LambdaFunctions.CallsLastArgument(name.Name.Substring(FunctionLambda.Prefix.Length)));
    }
}
