using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The dependencies of a value that a name of <c>LET</c> or a parameter of <c>LAMBDA</c> has.
/// </summary>
/// <param name="Areas">The areas, if the value can be a reference. <c>null</c> for a different value.</param>
/// <param name="Lambda">The lambda, if the value is a lambda that is known without a calculation.</param>
internal sealed record LocalDependency(List<SheetArea>? Areas, KnownLambda? Lambda);

/// <summary>
/// A <c>LAMBDA</c> function and the names that its result can use.
/// </summary>
/// <param name="Node">The function.</param>
/// <param name="LocalNames">The local names that the result can use.</param>
/// <param name="NameScope">The sheet of the defined name that contains the function.</param>
internal sealed record KnownLambda(LambdaNode Node, LocalNames<LocalDependency>? LocalNames, XLWorksheet? NameScope)
{
    /// <summary>
    /// The value of a defined name whose formula the parser can't read. The calculation throws before a call, so a call has
    /// no dependencies except its arguments.
    /// </summary>
    internal static readonly KnownLambda Unreadable = new(new LambdaNode([], 0, new ScalarNode(XLError.NameNotRecognized)), null, null);

    internal bool IsSame(KnownLambda? other)
    {
        return other is not null && ReferenceEquals(Node, other.Node) && ReferenceEquals(LocalNames, other.LocalNames) &&
               ReferenceEquals(NameScope, other.NameScope);
    }
}

/// <summary>
/// A call of a lambda whose dependencies the visitor looks for.
/// </summary>
internal sealed class LambdaCall
{
    private readonly KnownLambda _lambda;
    private readonly LocalDependency[] _arguments;

    internal LambdaCall(KnownLambda lambda, LocalDependency[] arguments)
    {
        _lambda = lambda;
        _arguments = arguments;
    }

    /// <summary>
    /// Does the result of the lambda have a call of the same lambda?
    /// </summary>
    internal bool IsRecursive { get; set; }

    internal bool HasSameLambda(KnownLambda lambda) => _lambda.IsSame(lambda);

    /// <summary>
    /// Do the areas of this call contain the areas of the <paramref name="arguments"/>? Then a call with the arguments
    /// has no dependency that this call does not have.
    /// </summary>
    internal bool Covers(LocalDependency[] arguments)
    {
        for (var i = 0; i < arguments.Length; ++i)
        {
            var (areas, lambda) = arguments[i];
            var (outerAreas, outerLambda) = _arguments[i];
            if (lambda is null ? outerLambda is not null : !lambda.IsSame(outerLambda))
                return false;

            if (areas is null)
                continue;

            foreach (var area in areas)
            {
                if (outerAreas is null || !outerAreas.Exists(x => XLHelper.SheetComparer.Equals(x.Name, area.Name) && x.Area.Covers(area.Area)))
                    return false;
            }
        }

        return true;
    }
}
