namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The value of a <c>LAMBDA</c> that a formula did not call. Each function and operator reads it as <c>#CALC!</c>, and
/// a cell shows this error too. <c>LET</c>, a defined name and an argument of a lambda keep the lambda.
/// </summary>
internal sealed class LambdaArray : ScalarArray
{
    internal LambdaArray(LambdaNode node, LocalNames<AnyValue>? localNames, CalcContext context)
        : base(XLError.Calculation, 1, 1)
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
