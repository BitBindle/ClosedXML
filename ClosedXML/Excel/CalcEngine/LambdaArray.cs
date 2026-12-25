namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The value of a <c>LAMBDA</c> that a formula did not call. An operator or a function that needs a number, a text or
/// a logical value reads it as <c>#VALUE!</c>. A function that selects a value, e.g. <c>IF</c>, keeps the lambda.
/// <c>LET</c>, a defined name and an argument of a lambda also keep it. The lambda itself is not an error, so
/// <c>ISERROR</c> is <c>FALSE</c>. If it is the result of the formula, the cell shows <c>#CALC!</c>.
/// </summary>
internal sealed class LambdaArray : ScalarArray
{
    internal LambdaArray(LambdaNode node, LocalNames<AnyValue>? localNames, CalcContext context)
        : base(XLError.IncompatibleValue, 1, 1)
    {
        Node = node;
        LocalNames = localNames;
        Context = context;
    }

    internal LambdaNode Node { get; }

    /// <summary>
    /// The local names at the position of the <c>LAMBDA</c> function. The calculation of the lambda can use them.
    /// </summary>
    internal LocalNames<AnyValue>? LocalNames { get; }

    /// <summary>
    /// The context of the formula that has the <c>LAMBDA</c> function. The formula of a defined name has its own context.
    /// </summary>
    internal CalcContext Context { get; }
}
